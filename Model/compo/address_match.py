"""Сравнение адресов из главной таблицы и из писем.

Использует общий модуль Model/address_module без дублирования конфигов.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

from constants import resource

from ..address_module import AddressNormaliser

_LOCALITY = {"г", "с", "п", "рп", "нп"}
_SKIP = {"индекс", "обл", "р-н"}
_STREET = {"тер", "мкр", "кв-л", "ш", "пр-кт", "пр-д", "ул", "пер", "наб", "бул", "пл", "туп", "жд ст"}
_HOUSE_LETTER = re.compile(r"^(\d[\d/]*)\s*([а-я])$")
_DOTTED_PREFIX = re.compile(r"^\s*([а-яё-]+)\.(?=[а-яё])", re.I)
# В реестрах УК и некоторых таблицах перед д./корп./лит./кв. нет запятой:
# "Садовая Д 15 Кв 4", "д. 21 корп.1". Делим их на части до разбора по запятым.
_INLINE_NUM = re.compile(
    r"(?<![,\s])\s+((?:д|дом|дм|корп|корпус|кор|стр|строение|кв|квартира|кв-ра|оф|офис)(?:\.\s*|\s+)(?=\d))",
    re.I,
)
_INLINE_LIT = re.compile(
    r"(?<![,\s])\s+((?:лит|литера|литер)(?:\.\s*|\s+)(?=[а-яёa-z](?:\b|[^а-яёa-z])))",
    re.I,
)

_normalisers: dict[str, AddressNormaliser] = {}


def _resolve_config(config_path: str | Path | None) -> Path:
    if config_path and Path(config_path).is_file():
        return Path(config_path)
    belly = resource("exe_belly/address_config.json")
    if belly.is_file():
        return belly
    return resource("Model/address_module/address_config.json")


def _norm(config_path: str | Path | None = None) -> AddressNormaliser:
    cfg = str(_resolve_config(config_path))
    if cfg not in _normalisers:
        _normalisers[cfg] = AddressNormaliser(cfg)
    return _normalisers[cfg]


def _text(s: str) -> str:
    return re.sub(r"\s+", " ", s.lower().replace("ё", "е")).strip(" .")


@dataclass(frozen=True)
class AddressKey:
    fixed: frozenset          # (вид, значение): д, лит, корп, стр, кв, оф
    streets: frozenset        # (вид, название): улицы, территории, микрорайоны
    unknown: frozenset        # нераспознанные части
    localities: frozenset     # названия городов, сёл и посёлков с явным маркером

    def matches(self, other: "AddressKey") -> bool:
        """self - адрес из таблицы, other - адрес из письма."""
        if self.fixed != other.fixed:
            return False
        if self.localities and other.localities and self.localities.isdisjoint(other.localities):
            return False
        street_names = {name for _, name in other.streets}
        untyped = other.unknown - street_names
        if any((kind, name) not in other.streets and name not in untyped for kind, name in self.streets):
            return False
        return self.unknown <= (street_names | other.unknown | other.localities)


def address_key(raw: str, config_path: str | Path | None = None) -> AddressKey:
    n = _norm(config_path)
    prepared = _INLINE_LIT.sub(r", \1", _INLINE_NUM.sub(r", \1", raw))
    fixed, streets, unknown, localities = set(), set(), set(), set()
    for chunk in prepared.split(","):
        # Сохраняем границу сокращения: иначе _clean склеит «ул.Садовая».
        prefix = _DOTTED_PREFIX.match(chunk)
        if prefix and n._resolve(prefix.group(1)):
            end = prefix.end()
            chunk = chunk[:end] + " " + chunk[end:]
        chunk = n._clean(chunk)
        if not chunk:
            continue
        canon, value = n._parse_chunk(chunk) or ("?", chunk)
        value = _text(value)
        if canon in _SKIP or not value:
            continue
        if canon in _LOCALITY:
            localities.add(value)
        elif canon == "д":
            m = _HOUSE_LETTER.match(value)
            if m:
                value = m.group(1)
                fixed.add(("лит", m.group(2)))
            fixed.add(("д", value))
        elif canon in _STREET:
            streets.add((canon, value))
        elif canon == "?":
            unknown.add(value)
        else:
            fixed.add((canon, value))
    return AddressKey(frozenset(fixed), frozenset(streets), frozenset(unknown), frozenset(localities))
