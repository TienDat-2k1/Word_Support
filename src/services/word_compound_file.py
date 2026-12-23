"""Đọc chữ ký và cờ bảo vệ của DOC Word 97–2003 trong gói CFB."""
from struct import unpack_from


SIGNATURE = bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1")
_END = 0xFFFFFFFE
_FREE = 0xFFFFFFFF


def inspect_doc(data):
    """Phân biệt DOC, Office mã hóa và các tệp CFB khác."""
    error = "Cấu trúc tệp DOC Word 97–2003 bị hỏng hoặc không được hỗ trợ."
    if len(data) < 512:
        raise ValueError(error)
    major, order, shift, mini_shift = unpack_from("<4H", data, 26)
    if (major, shift) not in ((3, 9), (4, 12)) or order != 0xFFFE or mini_shift != 6:
        raise ValueError(error)
    sector_size = 1 << shift
    sector_count = len(data) // sector_size - 1
    fat_count, first_directory = unpack_from("<2I", data, 44)
    mini_cutoff, first_mini_fat, mini_fat_count, first_difat, difat_count = unpack_from("<5I", data, 56)
    difat_slots = sector_size // 4 - 1
    max_difat = (max(fat_count - 109, 0) + difat_slots - 1) // difat_slots
    if not 0 < fat_count <= sector_count or difat_count > max_difat or mini_cutoff != 4096:
        raise ValueError(error)

    def sector(index):
        if not 0 <= index < sector_count:
            raise ValueError(error)
        offset = (index + 1) * sector_size
        return memoryview(data)[offset:offset + sector_size]

    words = f"<{sector_size // 4}I"
    difat = list(unpack_from("<109I", data, 76))
    next_sector = first_difat
    for _ in range(difat_count):
        numbers = unpack_from(words, sector(next_sector))
        difat.extend(numbers[:-1])
        next_sector = numbers[-1]
    fat = [index for index in difat if index != _FREE][:fat_count]
    if len(fat) != fat_count:
        raise ValueError(error)

    def chain(start):
        index, seen = start, set()
        while index != _END:
            if index in seen:
                raise ValueError(error)
            seen.add(index)
            yield sector(index)
            table, slot = divmod(index, sector_size // 4)
            if table >= len(fat):
                raise ValueError(error)
            index = unpack_from("<I", sector(fat[table]), slot * 4)[0]

    directories = tuple(chain(first_directory))
    if not directories or directories[0][66] != 5:
        raise ValueError(error)
    streams, visited = {}, set()
    root = unpack_from("<IQ", directories[0], 116)
    stack = [unpack_from("<I", directories[0], 76)[0]]
    while stack:
        entry = stack.pop()
        if entry == _FREE:
            continue
        block, item = divmod(entry, sector_size // 128)
        if entry in visited or block >= len(directories):
            raise ValueError(error)
        visited.add(entry)
        offset = item * 128
        directory = directories[block]
        stack.extend(unpack_from("<2I", directory, offset + 68))
        length, kind = unpack_from("<HB", directory, offset + 64)
        if kind != 2:
            continue
        if length < 2 or length > 64 or length % 2:
            raise ValueError(error)
        try:
            name = bytes(directory[offset:offset + length - 2]).decode("utf-16-le").casefold()
        except UnicodeError as exc:
            raise ValueError(error) from exc
        if name in ("worddocument", "encryptedpackage", "0table", "1table"):
            first, size = unpack_from("<IQ", directory, offset + 116)
            streams[name] = first, size & 0xFFFFFFFF if major == 3 else size
    if "encryptedpackage" in streams:
        raise ValueError("Tệp Word được mã hóa bằng mật khẩu. Hãy mở và lưu bản sao bỏ mật khẩu trước.")
    if "worddocument" not in streams:
        return ""
    first, size = streams["worddocument"]
    if size < 32:
        raise ValueError(error)
    if size >= mini_cutoff:
        head = sector(first)
    else:
        offset = first * 64
        root_size = root[1] & 0xFFFFFFFF if major == 3 else root[1]
        if not mini_fat_count or first_mini_fat >= sector_count or offset + 32 > root_size:
            raise ValueError(error)
        index, inner = divmod(offset, sector_size)
        for current, block in enumerate(chain(root[0])):
            if current == index:
                head = block[inner:inner + 64]
                break
        else:
            raise ValueError(error)
    identifier = unpack_from("<H", head)[0]
    flags = unpack_from("<H", head, 10)[0]
    if identifier != 0xA5EC:
        raise ValueError(error)
    if flags & 0x8100:
        raise ValueError("Tệp DOC được bảo vệ bằng mật khẩu. Hãy mở và lưu bản sao bỏ mật khẩu trước.")
    if ("1table" if flags & 0x0200 else "0table") not in streams:
        raise ValueError(error)
    return "doc"
