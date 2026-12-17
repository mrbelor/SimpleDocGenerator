"""Скрытые метаданные писем Word для последующей нарезки и компоновки PDF.

Устройство:
1. Полные данные каждой записи (или группы УК) пишутся JSON-строкой в штатные
   переменные документа Word: word/settings.xml -> <w:docVars> (sdg_meta, sdg_1..sdg_N).
   В интерфейсе Word они не видны, лимита 255 символов нет, правку и сохранение переживают.
2. Чтобы после конвертации Word -> PDF точно знать, на какой странице PDF начинается
   письмо N (даже если письмо заняло 2-3 листа или часть страниц удалили руками в Word),
   к первому абзацу каждого письма крепится заблокированный фоновый блок <wp:anchor>
   с обтеканием wrapNone в верхнем поле листа (2 мм от края) и белым текстом 1 пт [[SDG:N]].
   В потоке текста он занимает 0 пт, пустых листов не создаёт и через Ctrl+A не выделяется.
   Word 2007 получает ту же метку через VML в mc:Fallback, Word 2010+ через DrawingML.
"""

from __future__ import annotations

import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

FORMAT_VERSION = 1
META_VAR = "sdg_meta"
ROW_PREFIX = "sdg_"

# Символы, запрещённые стандартом XML 1.0 (иначе Word покажет окно о повреждении файла).
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_TAG_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
# PDF-экспорт Word на Windows вставляет пробелы между буквами и цифрами метки.
_STAMP_RE = re.compile(r"\[\s*\[\s*S\s*D\s*G\s*:\s*([0-9](?:\s*[0-9])*)\s*\]\s*\]")

# По схеме ECMA-376 (CT_Settings) элемент <w:docVars> обязан стоять строго до <w:rsids>
# и следующих за ним служебных блоков settings.xml.
_AFTER_DOCVARS = frozenset({
    "rsids",
    "mathPr",
    "attachedSchema",
    "themeFontLang",
    "clrSchemeMapping",
    "doNotIncludeSubdocsInStats",
    "doNotAutoCompressPictures",
    "forceUpgrade",
    "captions",
    "readModeInkLockDown",
    "smartTagType",
    "schemaLibrary",
    "shapeDefaults",
    "doNotEmbedSmartTags",
    "decimalSymbol",
    "listSeparator",
    "chartTrackingRefBased",
    "docId",
})


def _clean_str(val: object) -> str:
    if val is None:
        return ""
    return _ILLEGAL_XML_RE.sub("", str(val)).strip()


def clean_row_dict(item: dict) -> dict[str, str]:
    """Очищает словарь строки данных: без служебных __-ключей, пустых ячеек и битых символов."""
    out: dict[str, str] = {}
    for k, v in item.items():
        if not isinstance(k, str) or k.startswith("__"):
            continue
        ck = _clean_str(k)
        cv = _clean_str(v)
        if ck and cv:
            out[ck] = cv
    return out


def extract_template_columns(path_to_template: str | Path) -> list[str]:
    """Имена столбцов данных, реально упомянутые в тегах {{...}} шаблона Word."""
    cols: list[str] = []
    seen: set[str] = set()
    try:
        with zipfile.ZipFile(path_to_template) as z:
            xml_names = [
                n for n in z.namelist()
                if n == "word/document.xml" or (n.startswith("word/header") and n.endswith(".xml"))
                or (n.startswith("word/footer") and n.endswith(".xml"))
            ]
            for name in xml_names:
                raw_xml = z.read(name).decode("utf-8", "ignore")
                plain = re.sub(r"<[^>]+>", "", raw_xml)
                for m in _TAG_RE.finditer(plain):
                    expr = m.group(1).strip()
                    if expr.endswith(":table") or expr == ":table":
                        continue
                    field = expr.split(":", 1)[0].strip()
                    # Литерал имени подписи в кавычках ({{"Иванов И.И.":sign}}) - не столбец
                    if not field or field[0] in ('"', "'", "«", "“", "„", "&"):
                        continue
                    if field not in seen:
                        seen.add(field)
                        cols.append(_clean_str(field))
    except Exception:
        return []
    return [c for c in cols if c]


def _next_docpr_id(doc) -> int:
    max_id = 0
    for el in doc.element.xpath(".//*[local-name()='docPr']"):
        raw = el.get("id", "")
        if raw.isdigit():
            val = int(raw)
            if val > max_id:
                max_id = val
    return max_id + 1


def _anchor_run_xml(doc_id: int, index: int, in_cell: bool) -> str:
    """Одна метка: DrawingML для Word 2010+, резервный VML для Word 2007."""
    layout_cell = "1" if in_cell else "0"
    return (
        '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
        ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
        ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
        ' xmlns:v="urn:schemas-microsoft-com:vml"'
        ' xmlns:o="urn:schemas-microsoft-com:office:office"'
        ' xmlns:w10="urn:schemas-microsoft-com:office:word">'
        "<w:rPr><w:noProof/></w:rPr>"
        '<mc:AlternateContent><mc:Choice Requires="wps">'
        "<w:drawing>"
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"'
        f' behindDoc="1" locked="1" layoutInCell="{layout_cell}" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>360000</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>72000</wp:posOffset></wp:positionV>'
        '<wp:extent cx="3600000" cy="72000"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        "<wp:wrapNone/>"
        f'<wp:docPr id="{doc_id}" name="sdg_stamp_{index}"/>'
        "<wp:cNvGraphicFramePr/>"
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        "<wps:wsp>"
        '<wps:cNvSpPr txBox="1"/>'
        "<wps:spPr>"
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="72000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "<a:noFill/>"
        "<a:ln><a:noFill/></a:ln>"
        "</wps:spPr>"
        "<wps:txbx>"
        "<w:txbxContent>"
        "<w:p>"
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'
        "<w:r>"
        '<w:rPr><w:noProof/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
        '<w:color w:val="FFFFFF"/><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'
        f"<w:t>[[SDG:{index}]]</w:t>"
        "</w:r>"
        "</w:p>"
        "</w:txbxContent>"
        "</wps:txbx>"
        '<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" wrap="none"/>'
        "</wps:wsp>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing>"
        "</mc:Choice><mc:Fallback>"
        "<w:pict>"
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"'
        ' path="m,l,21600r21600,l21600,xe">'
        '<v:stroke joinstyle="miter"/>'
        '<v:path gradientshapeok="t" o:connecttype="rect"/>'
        "</v:shapetype>"
        f'<v:shape id="sdg_stamp_{index}" type="#_x0000_t202"'
        ' style="position:absolute;margin-left:28.34646pt;margin-top:5.66929pt;'
        'width:283.46457pt;height:5.66929pt;z-index:-251658240;'
        'mso-position-horizontal-relative:page;mso-position-vertical-relative:page;'
        'mso-wrap-style:none;v-text-anchor:top"'
        f' o:allowincell="{"t" if in_cell else "f"}" o:allowoverlap="t" filled="f" stroked="f">'
        '<v:textbox inset="0,0,0,0">'
        "<w:txbxContent><w:p>"
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'
        "<w:r>"
        '<w:rPr><w:noProof/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
        '<w:color w:val="FFFFFF"/><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'
        f"<w:t>[[SDG:{index}]]</w:t>"
        "</w:r></w:p></w:txbxContent>"
        "</v:textbox>"
        '<w10:wrap type="none" anchorx="page" anchory="page"/>'
        '<o:lock v:ext="edit" position="t"/>'
        "</v:shape></w:pict>"
        "</mc:Fallback></mc:AlternateContent>"
        "</w:r>"
    )


def stamp_letter_anchor(doc, index: int) -> None:
    """Крепит невидимую метку [[SDG:index]] к первому абзацу одного сгенерированного письма."""
    paragraphs = doc.element.body.xpath(".//w:p")
    if paragraphs:
        first_p = paragraphs[0]
    else:
        first_p = doc.add_paragraph()._p

    in_cell = any(anc.tag == qn("w:tc") for anc in first_p.iterancestors())
    run_el = parse_xml(_anchor_run_xml(_next_docpr_id(doc), index, in_cell))

    # По схеме OOXML <w:pPr> обязан оставаться первым дочерним элементом <w:p>
    ppr = first_p.find(qn("w:pPr"))
    if ppr is not None:
        ppr.addnext(run_el)
    else:
        first_p.insert(0, run_el)


def _dump_json(payload: dict) -> str:
    return json.dumps(payload, ensure_ascii=False, separators=(",", ":"))


def write_docvars(doc, kind: str, records: list[dict], tpl_cols: list[str] | None = None) -> None:
    """Записывает sdg_meta и sdg_1..sdg_N в word/settings.xml итогового документа."""
    settings = doc.settings.element
    docvars = settings.find(qn("w:docVars"))
    if docvars is not None:
        for child in list(docvars):
            name = child.get(qn("w:name"), "")
            if name == META_VAR or name.startswith(ROW_PREFIX):
                docvars.remove(child)
    else:
        docvars = OxmlElement("w:docVars")
        placed = False
        for child in settings:
            local = child.tag.split("}")[-1]
            if local in _AFTER_DOCVARS:
                child.addprevious(docvars)
                placed = True
                break
        if not placed:
            compat = settings.find(qn("w:compat"))
            if compat is not None:
                compat.addnext(docvars)
            else:
                settings.append(docvars)

    meta_payload = {
        "v": FORMAT_VERSION,
        "kind": kind,
        "count": len(records),
        "tpl_cols": [c for c in (tpl_cols or []) if c],
    }
    meta_el = OxmlElement("w:docVar")
    meta_el.set(qn("w:name"), META_VAR)
    meta_el.set(qn("w:val"), _dump_json(meta_payload))
    docvars.append(meta_el)

    for idx, rec in enumerate(records, 1):
        dv = OxmlElement("w:docVar")
        dv.set(qn("w:name"), f"{ROW_PREFIX}{idx}")
        dv.set(qn("w:val"), _dump_json(rec))
        docvars.append(dv)


def read_docvars(docx_path: str | Path) -> tuple[dict | None, dict[int, dict], str | None]:
    """Читает sdg_meta и sdg_N из .docx.

    Возвращает (meta, records_by_index, warning).
    Если меток в файле нет - (None, {}, None).
    Если метки повреждены или неизвестной версии - (None, {}, текст_предупреждения),
    чтобы программа не падала, а переключилась на резервный разбор текста PDF.
    """
    W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(docx_path) as z:
            if "word/settings.xml" not in z.namelist():
                return None, {}, None
            raw = z.read("word/settings.xml")
    except Exception:
        return None, {}, None

    try:
        root = ET.fromstring(raw)
    except Exception as e:
        return None, {}, f"Не удалось разобрать settings.xml ({e}), включён резервный поиск по тексту."

    raw_vars: dict[str, str] = {}
    for dv in root.iter(f"{W_NS}docVar"):
        name = dv.attrib.get(f"{W_NS}name") or dv.attrib.get("name") or ""
        val = dv.attrib.get(f"{W_NS}val") or dv.attrib.get("val") or ""
        if name == META_VAR or name.startswith(ROW_PREFIX):
            raw_vars[name] = val

    if not raw_vars:
        return None, {}, None

    meta: dict | None = None
    if META_VAR in raw_vars:
        try:
            parsed = json.loads(raw_vars[META_VAR])
            if isinstance(parsed, dict):
                meta = parsed
        except Exception:
            return None, {}, "Скрытый заголовок письма повреждён, включён резервный поиск по тексту."

    if meta is not None:
        ver = meta.get("v")
        if not isinstance(ver, int) or ver > FORMAT_VERSION:
            return None, {}, (
                f"Файл создан более новой версией программы (формат v{ver}), "
                "включён резервный поиск по тексту."
            )

    records: dict[int, dict] = {}
    for name, val in raw_vars.items():
        if not name.startswith(ROW_PREFIX):
            continue
        tail = name[len(ROW_PREFIX):]
        if not tail.isdigit():
            continue
        try:
            rec = json.loads(val)
        except Exception:
            return None, {}, f"Повреждена запись {name}, включён резервный поиск по тексту."
        if isinstance(rec, dict):
            records[int(tail)] = rec

    if not records:
        return None, {}, None

    if meta is None:
        sample = next(iter(records.values()))
        inferred_kind = "table" if isinstance(sample.get("addrs"), list) else "single"
        meta = {"v": FORMAT_VERSION, "kind": inferred_kind, "count": len(records), "tpl_cols": []}
    return meta, records, None


def find_page_stamps(pages_text: list[str]) -> list[list[int]]:
    """Для каждой страницы PDF возвращает список найденных меток [[SDG:N]] (по порядку без дублей)."""
    result: list[list[int]] = []
    for text in pages_text:
        seen: list[int] = []
        for m in _STAMP_RE.finditer(text):
            idx = int(re.sub(r"\s+", "", m.group(1)))
            if idx not in seen:
                seen.append(idx)
        result.append(seen)
    return result


def strip_stamps(text: str) -> str:
    """Убирает служебные метки [[SDG:N]] из текста страницы (для проверки пустых страниц и резерва)."""
    return _STAMP_RE.sub("", text)


def addresses_from_record(record: dict, table_column: str, tpl_cols: list[str] | None = None) -> list[str] | None:
    """Достаёт адрес(а) письма из записи docVars с защитой от переименования столбцов в Excel.

    1. Если есть готовый список addrs (реестр УК :table) - берём его.
    2. Иначе ищем в словаре строки столбец с тем же именем, который выбран в главной таблице.
    3. Если Почта России переименовала столбец после генерации писем - ищем единственный
       столбец адреса среди полей шаблона (а затем среди всех полей строки), исключая адрес УК и email.
    4. Если однозначно определить поле нельзя - возвращаем None (сработает резерв по тексту PDF).
    """
    addrs = record.get("addrs")
    if isinstance(addrs, list):
        cleaned = [str(a).strip() for a in addrs if str(a).strip()]
        if cleaned:
            return cleaned

    row = record.get("row")
    if not isinstance(row, dict) or not row:
        return None

    target = table_column.strip()
    if target in row and str(row[target]).strip():
        return [str(row[target]).strip()]

    target_low = target.lower().replace("ё", "е")
    for k, v in row.items():
        if k.strip().lower().replace("ё", "е") == target_low and str(v).strip():
            return [str(v).strip()]

    def _is_resident_addr_col(col_name: str) -> bool:
        low = col_name.strip().lower().replace("ё", "е")
        if "адрес" not in low:
            return False
        # Исключаем адрес офиса УК и электронный адрес
        if re.search(r"(?:^|[_\s])ук(?:$|[_\s])|электрон|e-?mail|почт", low):
            return False
        return True

    if tpl_cols:
        tpl_hits = [
            str(row[c]).strip()
            for c in tpl_cols
            if c in row and _is_resident_addr_col(c) and str(row[c]).strip()
        ]
        if len(tpl_hits) == 1:
            return tpl_hits

    row_hits = [str(v).strip() for k, v in row.items() if _is_resident_addr_col(k) and str(v).strip()]
    if len(row_hits) == 1:
        return row_hits

    return None
