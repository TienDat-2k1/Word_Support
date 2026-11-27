import unicodedata


def fold(s):
    """Bỏ dấu + chữ thường để so khớp gợi ý ('nguyen' khớp 'Nguyễn')."""
    s = s.replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
