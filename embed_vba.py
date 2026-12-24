"""AutoAlign.vb 내용을 KSAT Statistics.xlsm의 Output 시트 모듈에 넣는다.

  python embed_vba.py --check    # 두 내용이 같은지만 확인
  python embed_vba.py            # 넣기 (Excel에서 파일을 닫은 상태로)

xlsm(zip) 안의 vbaProject.bin만 바꾸고 다른 부품은 바이트 그대로 둔다. 매크로 보안 설정이나
VBA 프로젝트 보호 설정은 건드리지 않는다. 컴파일된 캐시는 지우며 Excel이 열 때 다시 만든다.
"""
import argparse
import os
import struct
import zipfile
from pathlib import Path

import olefile
from oletools.olevba import decompress_stream

HERE = Path(__file__).resolve().parent
BIN, MODULE = "xl/vbaProject.bin", "Sheet2"
END, FREE, FATSECT, NONE = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF


def compress(data):
    """MS-OVBA 2.4.1 압축."""
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk, body, i = data[start:start + 4096], bytearray(), 0
        while i < len(chunk):
            flags, tokens = 0, bytearray()
            for bit in range(8):
                if i >= len(chunk):
                    break
                bits = max(4, (i - 1).bit_length() if i > 1 else 0)
                longest = (0xFFFF >> bits) + 3
                size, at = 0, 0
                for n in range(3, min(longest, len(chunk) - i) + 1):
                    p = chunk.rfind(chunk[i:i + n], 0, i + n - 1)
                    if p < 0 or p >= i:
                        break
                    size, at = n, p
                if size:
                    tokens += struct.pack("<H", ((i - at - 1) << (16 - bits)) | (size - 3))
                    flags |= 1 << bit
                    i += size
                else:
                    tokens.append(chunk[i])
                    i += 1
            body.append(flags)
            body += tokens
        if len(body) > 4096:
            raise ValueError("압축되지 않는 구간은 지원하지 않습니다.")
        out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
    return bytes(out)


def build_cfb(streams):
    """{(이름, ...): 내용} -> OLE 복합 파일(v3)."""
    nodes = [{"name": "Root Entry", "type": 5, "kids": [], "data": b""}]
    index = {(): 0}
    for path, data in streams.items():
        for depth in range(1, len(path) + 1):
            key = tuple(path[:depth])
            if key not in index:
                index[key] = len(nodes)
                nodes.append({"name": path[depth - 1], "type": 2 if depth == len(path) else 1, "kids": [], "data": b""})
                nodes[index[key[:-1]]]["kids"].append(index[key])
        nodes[index[tuple(path)]]["data"] = data
    for n in nodes:
        n.update(left=NONE, right=NONE, child=NONE, black=1, start=0 if n["type"] == 1 else END, size=len(n["data"]))

    def tree(ids, depth, full):
        if not ids:
            return NONE
        mid = len(ids) // 2
        n = nodes[ids[mid]]
        n["black"] = int(depth < full)
        n["left"], n["right"] = tree(ids[:mid], depth + 1, full), tree(ids[mid + 1:], depth + 1, full)
        return ids[mid]

    for n in nodes:
        ids = sorted(n["kids"], key=lambda i: (len(nodes[i]["name"]), nodes[i]["name"].upper()))
        n["child"] = tree(ids, 0, (len(ids) + 1).bit_length() - 1)

    fat, body = [], bytearray()

    def store(data):
        if not data:
            return END
        first, count = len(fat), -(-len(data) // 512)
        fat.extend([*range(first + 1, first + count), END])
        body.extend(data.ljust(count * 512, b"\0"))
        return first

    mini, minifat = bytearray(), []
    for n in nodes[1:]:
        if n["type"] != 2 or not n["data"]:
            continue
        if len(n["data"]) >= 4096:
            n["start"] = store(n["data"])
        else:
            n["start"], count = len(minifat), -(-len(n["data"]) // 64)
            minifat.extend([*range(n["start"] + 1, n["start"] + count), END])
            mini.extend(n["data"].ljust(count * 64, b"\0"))
    nodes[0]["start"], nodes[0]["size"] = store(bytes(mini)), len(mini)
    minifat += [FREE] * (-len(minifat) % 128)
    minifat_at = store(struct.pack(f"<{len(minifat)}I", *minifat))
    directory = bytearray()
    for n in nodes:
        name = n["name"].encode("utf-16-le") + b"\0\0"
        directory += name.ljust(64, b"\0") + struct.pack("<HBBIII", len(name), n["type"], n["black"], n["left"], n["right"], n["child"])
        directory += bytes(16 + 4 + 16) + struct.pack("<IQ", n["start"], n["size"])
    empty = bytes(64) + struct.pack("<HBBIII", 0, 0, 0, NONE, NONE, NONE) + bytes(48)
    directory += empty * (-(len(directory) // 128) % 4)
    directory_at = store(bytes(directory))
    count = 1
    while (len(fat) + count + 127) // 128 > count:
        count += 1
    if count > 109:
        raise ValueError("파일이 너무 큽니다.")
    fat_at = list(range(len(fat), len(fat) + count))
    fat += [FATSECT] * count
    fat += [FREE] * (-len(fat) % 128)
    header = bytes.fromhex("D0CF11E0A1B11AE1") + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    header += struct.pack("<IIIIIIIIII", 0, count, directory_at, 0, 4096, minifat_at, len(minifat) // 128, END, 0, *fat_at[:1])
    header += struct.pack("<108I", *(fat_at[1:] + [FREE] * (109 - count)))
    return header + bytes(body) + struct.pack(f"<{len(fat)}I", *fat)


def module_offsets(directory):
    """dir 스트림에서 {모듈 이름: 오프셋 값의 위치}."""
    out, i, name = {}, 0, None
    while i + 6 <= len(directory):
        tag, size = struct.unpack_from("<HI", directory, i)
        if tag == 9:      # PROJECTVERSION은 길이 필드가 실제보다 작다
            size = 6
        if tag == 0x19:
            name = bytes(directory[i + 6:i + 6 + size]).decode("latin1")
        if tag == 0x31:
            out[name] = i + 6
        i += 6 + size
    return out


def read_source(raw):
    ole = olefile.OleFileIO(raw)
    directory = decompress_stream(bytearray(ole.openstream("VBA/dir").read()))
    at = struct.unpack_from("<I", directory, module_offsets(directory)[MODULE])[0]
    source = decompress_stream(bytearray(ole.openstream(["VBA", MODULE]).read()[at:])).decode("latin1")
    lines = source.replace("\r\n", "\n").split("\n")
    cut = next(i for i, x in enumerate(lines) if not x.startswith("Attribute "))
    return "\r\n".join(lines[:cut]) + "\r\n", "\r\n".join(lines[cut:])


def replace_module(raw, code):
    ole = olefile.OleFileIO(raw)
    head, _ = read_source(raw)
    streams = {tuple(p): ole.openstream(p).read() for p in ole.listdir() if not p[-1].startswith("__SRP_")}
    directory = bytearray(decompress_stream(bytearray(streams["VBA", "dir"])))
    for name, at in module_offsets(directory).items():
        start = struct.unpack_from("<I", directory, at)[0]
        streams["VBA", name] = compress((head + code).encode("latin1")) if name == MODULE else streams["VBA", name][start:]
        struct.pack_into("<I", directory, at, 0)
    streams["VBA", "dir"] = compress(bytes(directory))
    streams["VBA", "_VBA_PROJECT"] = bytes.fromhex("CC61FFFF000000")
    return build_cfb(streams)


def normalize(code):
    return "\n".join(x.rstrip() for x in code.replace("\r\n", "\n").strip("\n").split("\n"))


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("workbook", nargs="?", type=Path, default=HERE / "KSAT Statistics.xlsm")
    p.add_argument("--check", action="store_true")
    args = p.parse_args()
    code = (HERE / "AutoAlign.vb").read_text(encoding="ascii")
    with zipfile.ZipFile(args.workbook) as z:
        items = [(i, z.read(i)) for i in z.infolist()]
    raw = next(d for i, d in items if i.filename == BIN)
    if args.check:
        same = normalize(read_source(raw)[1]) == normalize(code)
        print("같음" if same else "다름")
        raise SystemExit(not same)
    new = replace_module(raw, code.replace("\n", "\r\n"))
    if normalize(read_source(new)[1]) != normalize(code):
        raise RuntimeError("다시 읽은 VBA가 AutoAlign.vb와 다릅니다. 파일을 바꾸지 않았습니다.")
    temp = args.workbook.with_suffix(".tmp")
    with zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as z:
        for i, d in items:
            z.writestr(i, new if i.filename == BIN else d)
    os.replace(temp, args.workbook)
    print(f"{args.workbook.name}: Output 모듈을 AutoAlign.vb로 바꿨습니다.")


if __name__ == "__main__":
    main()
