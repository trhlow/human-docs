"""Các phép tính của phần mềm vườn ươm."""


def ti_le_song(n0, n1, n2):
    """n0: số hạt đã gieo, n1: số cây còn trên khay, n2: số cây bệnh phải bỏ."""
    if n0 <= 0:
        return None
    return (n1 - n2) / n0 * 100


def ti_le_thanh_cay(n0, b):
    """b: số hạt không thành cây."""
    if n0 <= 0:
        return None
    return (n0 - b) / n0 * 100


def thoi_gian_tuoi(d0, luong_nuoc, luu_luong):
    """Van khóa thì lưu lượng bằng 0, không tính được thời gian tưới."""
    if luu_luong == 0:
        return None
    return d0 + luong_nuoc / luu_luong


def nuoc_moi_khay(sang, chieu, khay):
    if khay <= 0:
        return None
    return (sang + chieu) / khay
