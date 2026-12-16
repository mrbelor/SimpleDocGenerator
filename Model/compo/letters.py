"""Разбиение документов Word (.docx) и PDF на письма и извлечение адресов.

Поиск писем и проверка адресов выполняются напрямую по .docx без запуска Microsoft Word
и без предварительной конвертации в PDF. Перевод в PDF и точная нарезка страниц делаются
только на шаге сборки папок.

Два режима разбора:
1. Основной (файлы из SimpleDocGenerator v2.0+): границы писем определяются по скрытым
   меткам [[SDG:N]], а адреса берутся напрямую из переменных документа <w:docVars> (sdg_N).
   Поддерживаются письма и реестры УК любой длины (1, 2, 3 и более страниц), а также
   ручное удаление или редактирование страниц в Word.
2. Резервный (старые или внешние .docx без меток): поиск адресов по тексту страниц.

В обоих режимах проверяется однородность длины писем внутри документа: если отдельные
письма отличаются по числу страниц от большинства, в отчёт пишется предупреждение (варнинг),
не блокирующее сборку папок.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile

from pypdf import PdfReader

from ..docmeta import addresses_from_record, find_page_stamps, read_docvars, strip_stamps
from .errors import UserError

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

_START_RE = re.compile(r"(?:\bпо\s+адресу|(?:^|\n)\s*адрес)\s*:", re.I)
_END_RE = re.compile(
    r"\n\s*\n"
    r"|\n\s*Настоящий\s+акт\b"
    r"|\n\s*Уведомление\s+о\b"
    r"|\n\s*Сопроводительное\s+письмо\b"
    r"|\n\s*Уважаемый\b",
    re.I,
)
_LS_TAIL_RE = re.compile(r",?\s*(?:№\s*)?л/с\b.*$", re.I)
UK_PAGES = 2
UK_MARK = "Реестр"

_ROW = re.compile(r"^\s*\d+\s+\S+\s+(.+?)\s*\n\s*(?:с\s+)?\d\d\.\d\d\.\s?\d{4}", re.M | re.S)


@dataclass
class Letter:
    source: Path            # исходный Word (.docx)
    pages: list[int]        # номера страниц (в .docx или PDF), с 0
    addresses: list[str]    # адреса, относящиеся к этому письму


def _flat(s: str) -> str:
    """Текст в одну строку. Перенос после дефиса склеивается: "Немировича-\nДанченко"."""
    return re.sub(r"\s+", " ", re.sub(r"-\s*\n\s*", "-", s)).strip()


def read_pages(pdf: Path) -> list[str]:
    try:
        return [p.extract_text() or "" for p in PdfReader(str(pdf)).pages]
    except Exception as e:
        raise UserError(f'Не удалось прочитать PDF "{pdf.name}": {e}') from e


def _p_segments(p_el: ET.Element) -> list[str]:
    """Разбивает параграф Word на текстовые куски по явным разрывам страниц <w:br w:type='page'/>."""
    segs: list[str] = []
    buf: list[str] = []

    def walk(node: ET.Element) -> None:
        for child in node:
            tag = child.tag
            if tag == f"{_W_NS}txbxContent":
                tx = "".join(t.text for t in child.iter(f"{_W_NS}t") if t.text).strip()
                if tx:
                    buf.append(f" {tx} ")
            elif tag == f"{_W_NS}t":
                if child.text:
                    buf.append(child.text)
            elif tag == f"{_W_NS}tab":
                buf.append(" ")
            elif tag == f"{_W_NS}br":
                btype = child.attrib.get(f"{_W_NS}type") or child.attrib.get("type")
                if btype == "page":
                    segs.append("".join(buf).strip())
                    buf.clear()
                else:
                    buf.append("\n")
            else:
                walk(child)

    walk(p_el)
    segs.append("".join(buf).strip())
    return segs


def read_docx_pages(docx_path: Path) -> list[str]:
    """Извлекает логические страницы напрямую из word/document.xml без запуска Word."""
    try:
        with zipfile.ZipFile(docx_path) as zf:
            raw_xml = zf.read("word/document.xml")
        root = ET.fromstring(raw_xml)
    except Exception as e:
        raise UserError(f'Не удалось прочитать файл Word "{docx_path.name}": {e}') from e

    body = root.find(f"{_W_NS}body")
    if body is None:
        return [""]

    pages: list[str] = []
    cur_lines: list[str] = []

    def flush() -> None:
        pages.append("\n".join(cur_lines))
        cur_lines.clear()

    def collect_table_lines(tbl_el: ET.Element) -> list[str]:
        t_lines: list[str] = []
        for tr in tbl_el.findall(f"{_W_NS}tr"):
            cells: list[str] = []
            for tc in tr.findall(f"{_W_NS}tc"):
                c_lines: list[str] = []
                for sub in tc:
                    if sub.tag == f"{_W_NS}p":
                        for seg in _p_segments(sub):
                            if seg:
                                c_lines.append(seg)
                    elif sub.tag == f"{_W_NS}tbl":
                        c_lines.extend(collect_table_lines(sub))
                cells.append("\n".join(c_lines))
            t_lines.append("  ".join(cells))
        return t_lines

    def walk_block_container(container: ET.Element) -> None:
        for child in container:
            if child.tag == f"{_W_NS}p":
                ppr = child.find(f"{_W_NS}pPr")
                if ppr is not None and cur_lines:
                    pbb = ppr.find(f"{_W_NS}pageBreakBefore")
                    if pbb is not None:
                        val = pbb.attrib.get(f"{_W_NS}val") or pbb.attrib.get("val") or "true"
                        if str(val).lower() not in ("0", "false", "off"):
                            flush()

                for idx, seg in enumerate(_p_segments(child)):
                    if idx > 0:
                        flush()
                    if seg:
                        cur_lines.append(seg)

                if ppr is not None:
                    sect = ppr.find(f"{_W_NS}sectPr")
                    if sect is not None:
                        st = sect.find(f"{_W_NS}type")
                        sval = (st.attrib.get(f"{_W_NS}val") or st.attrib.get("val")) if st is not None else "nextPage"
                        if sval != "continuous":
                            flush()
            elif child.tag == f"{_W_NS}tbl":
                cur_lines.extend(collect_table_lines(child))
            elif child.tag == f"{_W_NS}sdt":
                sdt_content = child.find(f"{_W_NS}sdtContent")
                if sdt_content is not None:
                    walk_block_container(sdt_content)

    walk_block_container(body)
    if cur_lines or not pages:
        flush()
    while len(pages) > 1 and not pages[-1].strip():
        pages.pop()
    return pages


def _extract_single_address_from_text(text: str) -> str | None:
    m = _START_RE.search(text)
    if not m:
        return None
    rest = text[m.end():]
    block = _END_RE.split(rest, maxsplit=1)[0]
    address = _LS_TAIL_RE.sub("", _flat(block)).rstrip(" .,")
    return address or None


def _extract_uk_addresses_from_texts(page_texts: list[str]) -> list[str]:
    addrs: list[str] = []
    # Сначала страницы реестра (со 2-й), а если письмо одностраничное - все страницы
    targets = page_texts[1:] if len(page_texts) > 1 else page_texts
    for t in targets:
        addrs.extend(_flat(m.group(1)) for m in _ROW.finditer(t))
    if not addrs and len(page_texts) > 1:
        addrs.extend(_flat(m.group(1)) for m in _ROW.finditer(page_texts[0]))
    return [a for a in addrs if a]


def split_letters(pages: list[str], source: Path) -> list[Letter]:
    """Резервный разбор пакетов 1, 2, 3 по тексту страниц."""
    letters: list[Letter] = []
    for i, text in enumerate(pages):
        m = _START_RE.search(text)
        if not m:
            if not letters:
                raise UserError(
                    f'Файл "{source.name}", страница {i + 1}: перед ней нет начала письма '
                    '(слов "по адресу:" или "Адрес:"). Проверьте, что выбран правильный пакет.')
            letters[-1].pages.append(i)
            continue
        rest = text[m.end():]
        block = _END_RE.split(rest, maxsplit=1)[0]
        address = _LS_TAIL_RE.sub("", _flat(block)).rstrip(" .,")
        if not address:
            raise UserError(f'Файл "{source.name}", страница {i + 1}: после "{m.group(0).strip()}" нет адреса.')
        letters.append(Letter(source, [i], [address]))
    if not letters:
        raise UserError(f'В файле "{source.name}" не найдено ни одного письма (слов "по адресу:" или "Адрес:").')
    return letters


def split_uk(pages: list[str], source: Path) -> list[Letter]:
    """Резервный разбор пакета УК по тексту страниц (для старых файлов без меток)."""
    if len(pages) % UK_PAGES:
        raise UserError(
            f'Файл УК "{source.name}": {len(pages)} стр., а должно делиться на {UK_PAGES} '
            "(каждое письмо УК = письмо + реестр).")
    letters = []
    for i in range(0, len(pages), UK_PAGES):
        reg = pages[i + 1]
        if UK_MARK not in reg:
            raise UserError(f'Файл УК "{source.name}", страница {i + 2}: нет слова "{UK_MARK}". '
                            "Ожидалась страница реестра.")
        addrs = [_flat(m.group(1)) for m in _ROW.finditer(reg)]
        if not addrs:
            raise UserError(f'Файл УК "{source.name}", страница {i + 2}: в реестре нет ни одного адреса.')
        letters.append(Letter(source, [i, i + 1], addrs))
    if not letters:
        raise UserError(f'В файле УК "{source.name}" нет страниц.')
    return letters


def _split_stamped(
    raw_pages: list[str],
    page_stamps: list[list[int]],
    meta: dict,
    records: dict[int, dict],
    source: Path,
    packet: str,
    table_column: str,
) -> tuple[list[Letter], list[str]]:
    """Основной разбор по меткам [[SDG:N]] и записям <w:docVars>."""
    warnings: list[str] = []
    kind = meta.get("kind")
    if packet == "УК" and kind == "single":
        raise UserError(
            f'Файл "{source.name}" отмечен как пакет УК, но сгенерирован как обычные письма '
            "(без реестра :table). Проверьте выбранный пакет."
        )
    if packet != "УК" and kind == "table":
        raise UserError(
            f'Файл "{source.name}" отмечен как пакет {packet}, но сгенерирован как реестр УК (:table). '
            "Выберите для него пакет УК."
        )

    groups: list[tuple[int, list[int]]] = []
    for i, stamps in enumerate(page_stamps):
        if len(stamps) > 1:
            nums = ", ".join(f"№{s}" for s in stamps)
            raise UserError(
                f'Файл "{source.name}", страница {i + 1}: на одной странице оказались сразу несколько писем '
                f"({nums}). Проверьте разрывы страниц в Word."
            )
        if not stamps:
            if not groups:
                if strip_stamps(raw_pages[i]).strip():
                    raise UserError(
                        f'Файл "{source.name}", страница {i + 1}: перед первым письмом есть лишняя страница '
                        "с текстом. Проверьте начало документа."
                    )
                warnings.append(
                    f'Файл "{source.name}", страница {i + 1}: пустая страница в начале документа пропущена.'
                )
                continue
            groups[-1][1].append(i)
        else:
            groups.append((stamps[0], [i]))

    if not groups:
        raise UserError(f'В файле "{source.name}" нет страниц с письмами.')

    tpl_cols = meta.get("tpl_cols") if isinstance(meta.get("tpl_cols"), list) else None
    letters: list[Letter] = []
    text_fallback_pages: list[int] = []

    for idx, p_indices in groups:
        rec = records.get(idx)
        addrs = addresses_from_record(rec, table_column, tpl_cols) if rec is not None else None
        if not addrs:
            clean_texts = [strip_stamps(raw_pages[p]) for p in p_indices]
            if packet == "УК":
                addrs = _extract_uk_addresses_from_texts(clean_texts)
            else:
                one = _extract_single_address_from_text(clean_texts[0])
                addrs = [one] if one else []
            if not addrs:
                raise UserError(
                    f'Файл "{source.name}", страница {p_indices[0] + 1} (письмо №{idx}): '
                    f'не удалось определить адрес ни из метаданных по столбцу "{table_column}", ни из текста.'
                )
            text_fallback_pages.append(p_indices[0] + 1)
        letters.append(Letter(source, p_indices, addrs))

    if text_fallback_pages:
        sample = ", ".join(map(str, text_fallback_pages[:5]))
        more = f" и ещё {len(text_fallback_pages) - 5}" if len(text_fallback_pages) > 5 else ""
        warnings.append(
            f'Файл "{source.name}": для {len(text_fallback_pages)} писем (стр. {sample}{more}) '
            f'столбец "{table_column}" не найден в метаданных, адрес взят из текста страницы.'
        )

    return letters, warnings


def check_page_anomalies(letters: list[Letter], source: Path) -> str | None:
    """Ловит подозрительное расхождение числа страниц у отдельных писем внутри одного файла."""
    if len(letters) < 2:
        return None
    counts = Counter(len(lt.pages) for lt in letters)
    if len(counts) <= 1:
        return None

    usual_len, usual_freq = counts.most_common(1)[0]
    if usual_freq > len(letters) / 2:
        outliers = [(num, lt) for num, lt in enumerate(letters, 1) if len(lt.pages) != usual_len]
        items = "; ".join(
            f"письмо №{num} (стр. {', '.join(str(p + 1) for p in lt.pages)} - {len(lt.pages)} стр.)"
            for num, lt in outliers[:8]
        )
        more = f" и ещё {len(outliers) - 8}" if len(outliers) > 8 else ""
        return (
            f'Файл "{source.name}": обычно в письме {usual_len} стр., но отличается ({len(outliers)} шт.): '
            f"{items}{more}. Проверьте эти страницы в Word или продолжите сборку."
        )

    dist = ", ".join(f"по {ln} стр. - {cnt} шт." for ln, cnt in sorted(counts.items()))
    return (
        f'Файл "{source.name}": у писем разное число страниц ({dist}). '
        "Проверьте документ в Word или продолжите сборку."
    )


def _parse_pages(
    raw_pages: list[str],
    source: Path,
    packet: str,
    table_column: str,
    missing_stamps_where: str,
) -> tuple[list[Letter], list[str]]:
    warnings: list[str] = []
    meta, records, meta_warn = read_docvars(source)
    if meta_warn:
        warnings.append(f'Файл "{source.name}": {meta_warn}')

    page_stamps = find_page_stamps(raw_pages)
    has_stamps = any(page_stamps)

    if records and has_stamps and meta is not None:
        letters, stamp_warns = _split_stamped(
            raw_pages, page_stamps, meta, records, source, packet, table_column
        )
        warnings.extend(stamp_warns)
    else:
        if records and not has_stamps:
            warnings.append(
                f'Файл "{source.name}": скрытые метки страниц не найдены в {missing_stamps_where}, '
                "включён резервный поиск по тексту."
            )
        clean_pages = [strip_stamps(p) for p in raw_pages]
        letters = split_uk(clean_pages, source) if packet == "УК" else split_letters(clean_pages, source)

    anomaly = check_page_anomalies(letters, source)
    if anomaly:
        warnings.append(anomaly)

    return letters, warnings


def find_letters_docx(
    source: Path,
    packet: str,
    table_column: str = "Адрес",
) -> tuple[list[Letter], list[str]]:
    """Ищет письма и проверяет адреса напрямую в .docx (до любой конвертации в PDF)."""
    raw_pages = read_docx_pages(source)
    return _parse_pages(raw_pages, source, packet, table_column, missing_stamps_where="документе")


def find_letters(
    pdf: Path,
    source: Path,
    packet: str,
    table_column: str = "Адрес",
) -> tuple[list[Letter], list[str]]:
    """Ищет письма и точные номера страниц в готовом PDF (на шаге сборки папок)."""
    raw_pages = read_pages(pdf)
    return _parse_pages(raw_pages, source, packet, table_column, missing_stamps_where="PDF")
