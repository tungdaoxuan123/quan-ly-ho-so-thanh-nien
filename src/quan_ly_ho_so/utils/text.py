"""Vietnamese-aware text normalization shared by the cache and form layers."""

import unicodedata

from quan_ly_ho_so.word.export import text

BIRTH_NAME_HEADER = "Tên khai sinh"
COMMON_NAME_HEADER = "TÊN THƯỜNG DÙNG"


def normalized_header(value):
    return text(value).replace("\r\n", "\n")


def display_value(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    return text(value)


def format_birth_name(value):
    """Always uppercase 'Tên khai sinh'."""
    return display_value(value).upper()


def format_common_name(value):
    """Always capitalize the first character of each word for 'TÊN THƯỜNG DÙNG'."""
    return display_value(value).title()


def format_field_value(header, value):
    """Normalize name fields according to their casing rules; leave other fields as-is."""
    text_value = display_value(value)
    if not text_value:
        return ""
    if header == BIRTH_NAME_HEADER:
        return text_value.upper()
    if header == COMMON_NAME_HEADER:
        return text_value.title()
    return text_value


def fold(value):
    """Case- and accent-insensitive text used for Vietnamese search."""
    value = display_value(value).casefold().replace("đ", "d")
    return "".join(char for char in unicodedata.normalize("NFD", value) if unicodedata.category(char) != "Mn")
