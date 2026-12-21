"""Подписи монтёров в Word: {{Поле:sign}}.

Подпись берётся из папки <папка шаблонов>/Подписи/<значение поля>/: любая картинка, случайно,
у одного и того же человека без повтора подряд. Два способа отметить место:
- картинка-заглушка с замещающим текстом {{Поле:sign}}: подпись встаёт в её рамку
  (размер, место и обтекание из шаблона, пропорции подписи сохраняются);
- тег {{Поле:sign}} прямо в тексте: подпись встаёт в строку, высотой SIGN_HEIGHT.
Без кавычек слева столбец данных, в кавычках имя: {{"Валера":sign}} берёт папку «Валера»
без всякого столбца. Кавычки любые: " « » “ ” '.

Имя в данных и имя папки сравниваются только по буквам и цифрам, без регистра, ё = е,
латинские буквы-двойники = русские: «Александров А.Т.» = папка «Александров А Т».
Инициалы вместо имени, другой порядок слов, опечатка - разные люди: ошибка, а не догадка.
"""

import html
import io
import random
import re
from pathlib import Path

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Mm
from docxtpl import InlineImage
from PIL import Image

SIGNS_DIR = "Подписи"
CHECKS_DIR = "Галочки"
PLACEHOLDER_FILE = "заглушка.png"

SIGN_HEIGHT = Mm(12)  # подпись тегом в тексте
_EXT = (".png", ".jpg", ".jpeg")
_MARK = "@@sign@@"  # метки в замещающем тексте заглушки между render и подменой: столбец
_CHECK_MARK = "@@check@@"
_MARK_NAME = "@@signname@@"  # и имя в кавычках
_QO = r"(?:&quot;|&apos;|[\"'«“„])"  # открывающая кавычка, как она лежит в XML
_QC = r"(?:&quot;|&apos;|[\"'»”“])"
_ALT_RE = re.compile(r'\b(descr|title)="\{\{\s*(?:' + _QO + r'([^{}]+?)' + _QC + r'|([^{}:"]+?))\s*:\s*sign\s*\}\}"')
_CHECK_ALT_RE = re.compile(
    r'\b(descr|title)="\{\{\s*([^{}=:"]+?)\s*=\s*' + _QO
    + r'([^{}"]+?)' + _QC + r'\s*:\s*check\s*\}\}'
    # Word may append the imported image path on a separate line.
    + r'(?:(?:&#xA;|&#10;|\n)+(?:[A-Za-z]:[\\/]|/)[^"]*[\\/]заглушка(?:_подписи)?\.png)?"'
)
_CHECK_TAG = '{{Место установки="Тамбур":check}}'
_ATTR_CHECK_RE = re.compile(r'\b(?:descr|title)="([^"]*\{\{[^{}]*:\s*check\s*\}\}[^"]*)"', re.I)
_ATTR_SIGN_RE = re.compile(r'\b([a-zA-Z0-9_:-]+)="([^"]*\{\{[^{}]*:\s*sign\s*\}\}[^"]*)"')
_TEXT_NAME_RE = re.compile(r"\{\{\s*" + _QO + r"([^{}]+?)" + _QC + r"\s*:\s*sign\s*\}\}")
_TEXT_COL_RE = re.compile(r"\{\{\s*([^{}:\"'«»“”„]+?)\s*:\s*sign\s*\}\}")
_BAD_SIGN_RE = re.compile(r"(?:__|(?<!^[a-zA-Z]):)\s*(?:sign|sing|images?)\b|\{[^{}]*\b(?:sign|sing|images?)\b", re.I)


def _is_placeholder_alt(value: str) -> bool:
    label = value.strip().casefold()
    return label in ("заглушка", PLACEHOLDER_FILE) or "заглушка_подписи" in label


def _missing_col(col: str, item: dict) -> ValueError:
    cols = ", ".join(k for k in item if isinstance(k, str) and "__" not in k)
    avail = f" (доступные столбцы: {cols})" if cols else ""
    return ValueError(
        f'В шаблоне подпись по столбцу "{col}", но такого столбца нет в данных{avail}.\n'
        'Проверьте название столбца с учётом заглавных букв или укажите имя человека в кавычках: {{"Иванов И.И.":sign}}.'
    )


def mark_placeholders(xml: str) -> str:
    """Замещающий текст заглушки (descr или title) {{Поле:sign}} / {{"Имя":sign}} -> метка, чтобы jinja его не трогал."""
    def sub(m):
        attr, name, col = m.group(1), m.group(2), m.group(3)
        return f'{attr}="{_MARK_NAME}{name}"' if name is not None else f'{attr}="{_MARK}{col}"'
    xml = _ALT_RE.sub(sub, xml)
    xml = _CHECK_ALT_RE.sub(
        lambda m: f'{m[1]}="{_CHECK_MARK}{m[2].strip()}={m[3].strip()}"', xml)
    bad_check = _ATTR_CHECK_RE.search(xml)
    if bad_check:
        raise ValueError(f'В замещающем тексте картинки оставьте только тег вида {_CHECK_TAG}.')

    bad = _ATTR_SIGN_RE.search(xml)
    if bad:
        attr, val = bad.group(1), html.unescape(bad.group(2))
        if attr in ("descr", "title"):
            raise ValueError(
                f'В «Замещающем тексте» картинки лишний текст вокруг тега подписи: "{val}".\n'
                'Оставьте там только сам тег, например {{фио:sign}} или {{"Иванов И.И.":sign}}.'
            )
        raise ValueError(
            f'Тег подписи "{val}" найден в служебном свойстве объекта ({attr}).\n'
            "Укажите его в «Замещающем тексте» картинки или прямо в тексте документа."
        )
    return xml


class _MissingColSign:
    """{{Поле:sign}} в тексте, когда столбца нет в данных: ошибка при подстановке."""

    def __init__(self, col: str, context: dict):
        self.col, self.context = col, context

    def __str__(self):
        raise _missing_col(self.col, self.context)


def mark_text_names(xml: str, tpl, context: dict) -> str:
    """{{"Имя":sign}} и отсутствующие {{Столбец:sign}} в тексте -> ключи в контексте."""
    signer = getattr(tpl, "signer", None)
    if signer is None:
        return xml

    def sub_name(m):
        key = f"__signname_{len(context)}"
        context[key] = _TextSign(tpl, signer, html.unescape(m.group(1)), tpl.sign_row)
        return "{{" + key + "}}"

    def sub_col(m):
        col = html.unescape(m.group(1)).strip()
        if col in context:
            return m.group(0)
        key = f"__signmissing_{len(context)}"
        context[key] = _MissingColSign(col, context)
        return "{{" + key + "}}"

    xml = _TEXT_NAME_RE.sub(sub_name, xml)
    return _TEXT_COL_RE.sub(sub_col, xml)


_TWINS = str.maketrans("abcehkmoptxy", "авсенкмортху")  # латиница, похожая на кириллицу


def _key(name) -> str:
    s = str(name).lower().replace("ё", "е").translate(_TWINS)
    return "".join(ch for ch in s if ch.isalnum())


class Signer:
    """Выбирает подписи на одну генерацию: помнит предыдущую у каждого человека."""

    def __init__(self, template_path):
        self.root = Path(template_path).parent / SIGNS_DIR
        self.checks = self.root.with_name(CHECKS_DIR)
        self._check_files = None
        self._dirs = None
        self._last = {}

    def _folders(self) -> dict:
        if self._dirs is None:
            self._dirs = {}
            if self.root.is_dir():
                for d in self.root.iterdir():
                    if d.is_dir():
                        self._dirs.setdefault(_key(d.name), []).append(d)
        return self._dirs

    def pick(self, name, row) -> Path:
        key = _key(name)
        if not key:
            raise ValueError(f"Запись {row}: пустое имя, не знаю, чью подпись ставить")
        found = self._folders().get(key, [])
        if len(found) > 1:
            names = ", ".join(f'"{d.name}"' for d in found)
            raise ValueError(f'Для "{name}" подходит несколько папок с подписями: {names}')
        files = sorted(
            p for p in found[0].iterdir()
            if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in _EXT
        ) if found else []
        if not files:
            raise ValueError(
                f'Нет подписей для "{name}" (запись {row}).\n'
                f"Положите картинки в папку «{SIGNS_DIR}/{str(name).strip()}» в папке шаблонов."
            )
        f = random.choice([p for p in files if p != self._last.get(key)] or files)
        self._last[key] = f
        return f

    def pick_check(self) -> Path:
        if self._check_files is None:
            self._check_files = sorted(
                p for p in self.checks.glob("*")
                if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in _EXT
                and not _is_placeholder_alt(p.name)
            )
        if not self._check_files:
            raise ValueError(f'Положите картинки галочек PNG или JPG в папку «{self.checks}».')
        return random.choice(self._check_files)


def check_matches(item: dict, col: str, expected: str) -> bool:
    if col not in item:
        raise ValueError(f'В таблице нет столбца «{col}» для тега галочки.')
    return str(item[col]).strip().casefold() == expected.casefold()


class _TextSign(InlineImage):
    """{{Поле:sign}} в тексте: подпись выбирается, только если тег реально есть в шаблоне."""

    def __init__(self, tpl, signer, name, row):
        super().__init__(tpl, None, height=SIGN_HEIGHT)
        self.signer, self.name, self.row = signer, name, row

    def _insert_image(self):
        self.image_descriptor = str(self.signer.pick(self.name, self.row))
        # python-docx отдаёт XML картинки с отступами; убираем их, как это делает чтение docx
        return re.sub(r">\s+<", "><", super()._insert_image())


def text_signs(tpl, context: dict, signer: Signer, row: int) -> dict:
    """Ключи Поле__sign для тегов в тексте."""
    return {f"{k}__sign": _TextSign(tpl, signer, v, row)
            for k, v in context.items() if isinstance(k, str) and not k.startswith("__")}


def _story_parts(docx):
    yield docx.part
    for rel in docx.part.rels.values():
        if rel.reltype in (RT.HEADER, RT.FOOTER):
            yield rel.target_part


def _fit(drawing, path: Path) -> None:
    """Вписать подпись в рамку заглушки без искажения, по центру рамки."""
    ext = drawing.find(qn("wp:extent"))
    cx, cy = int(ext.get("cx")), int(ext.get("cy"))
    w, h = Image.open(path).size
    if w * cy > h * cx:  # подпись шире рамки
        ncx, ncy = cx, max(1, cx * h // w)
    else:
        ncx, ncy = max(1, cy * w // h), cy
    for e in (ext, drawing.find(".//" + qn("a:xfrm") + "/" + qn("a:ext"))):
        if e is not None:
            e.set("cx", str(ncx))
            e.set("cy", str(ncy))
    for tag, shift in (("wp:positionH", (cx - ncx) // 2), ("wp:positionV", (cy - ncy) // 2)):
        off = drawing.find(qn(tag) + "/" + qn("wp:posOffset"))
        if off is not None:
            off.text = str(int(off.text) + shift)


def swap_placeholders(tpl, item: dict, row: int, signer: Signer) -> None:
    """После render: каждая заглушка с меткой в descr или title получает свою подпись."""
    for part in _story_parts(tpl.docx):
        for docpr in list(part.element.iter(qn("wp:docPr"))):
            drawing = docpr.getparent()
            cnvpr = drawing.find(".//" + qn("pic:cNvPr"))
            els = [e for e in (docpr, cnvpr) if e is not None]
            tags = set()
            for e in els:
                for attr in ("descr", "title"):
                    v = e.get(attr, "")
                    if v.startswith(_MARK_NAME):
                        tags.add((_MARK_NAME, v[len(_MARK_NAME):]))
                    elif v.startswith(_MARK):
                        tags.add((_MARK, v[len(_MARK):]))
                    elif v.startswith(_CHECK_MARK):
                        tags.add((_CHECK_MARK, v[len(_CHECK_MARK):]))
            if len(tags) > 1:
                raise ValueError(
                    f'У картинки "{docpr.get("name", "")}" указаны два разных тега '
                    "в «Заголовке» и «Описании». Оставьте один."
                )
            if not tags:
                for e in els:
                    for attr in ("descr", "title"):
                        v = e.get(attr, "")
                        if _BAD_SIGN_RE.search(v):
                            shown = v.replace("__", ":")
                            raise ValueError(
                                f'Неверный тег подписи в «Замещающем тексте» картинки: "{shown}".\n'
                                'Напишите в формате {{Столбец:sign}} или {{"Имя":sign}}.'
                            )
                for e in els:
                    for attr in ("descr", "title"):
                        if _is_placeholder_alt(e.get(attr, "")):
                            raise ValueError(
                                "В шаблоне вставлена картинка-заглушка, но в её «Замещающем тексте» "
                                f'не указан тег подписи или галочки, например {_CHECK_TAG}.'
                            )
                continue
            mark, raw_val = next(iter(tags))
            if mark == _CHECK_MARK:
                col, expected = raw_val.split("=", 1)
                if not check_matches(item, col, expected):
                    wrapper = drawing.getparent()
                    wrapper.getparent().remove(wrapper)
                    continue
                path = signer.pick_check()
                name = f"Галочка: {expected}"
            else:
                if mark == _MARK_NAME:
                    name = raw_val
                else:
                    if raw_val not in item:
                        raise _missing_col(raw_val, item)
                    name = item[raw_val]
                path = signer.pick(name, row)
            image = part.package.get_or_add_image_part(io.BytesIO(path.read_bytes()))
            drawing.find(".//" + qn("a:blip")).set(qn("r:embed"), part.relate_to(image, RT.IMAGE))
            _fit(drawing, path)
            for e in els:
                for attr in ("descr", "title"):
                    v = e.get(attr, "")
                    if v.startswith(mark) or _is_placeholder_alt(v):
                        e.set(attr, str(name))
