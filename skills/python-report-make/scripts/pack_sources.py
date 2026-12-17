"""Package an explicit list of reviewed source and input files."""
import argparse
import io
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


def pack(source, output, filenames):
    source = source.resolve(strict=True)
    if not source.is_dir() or output.suffix.lower() != ".zip":
        raise ValueError("需要源码目录和 .zip 输出路径")
    files = {}
    normalized = set()
    for name in filenames:
        rel = Path(name)
        if not rel.parts or rel.anchor or any(
            p.startswith(".") or p.lower() in {"venv", "__pycache__", "node_modules"}
            or ":" in p or "\\" in p for p in rel.parts
        ):
            raise ValueError(f"请使用源码目录内的相对路径 {name}")
        if rel.suffix.lower() not in {".py", ".txt", ".csv", ".json"}:
            raise ValueError(f"不支持的文件类型 {name}")
        file = source / rel
        if file.resolve(strict=True) != file or not file.is_file():
            raise ValueError(f"请检查软链接或特殊文件 {name}")
        key = rel.as_posix()
        if key.casefold() in normalized:
            raise ValueError(f"重复文件名 {name}")
        normalized.add(key.casefold())
        files[key] = file.read_bytes()
    if not any(k.lower().endswith(".py") for k in files):
        raise ValueError("至少选择一个 .py 文件")
    data = io.BytesIO()
    with ZipFile(data, "w", ZIP_DEFLATED) as archive:
        for key, content in files.items():
            archive.writestr(key, content)
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("xb") as f:
        f.write(data.getvalue())
    with ZipFile(output) as archive:
        if (archive.testzip() is not None or archive.namelist() != list(files)
                or any(archive.read(k) != v for k, v in files.items())):
            raise ValueError("归档校验失败")
    print("\n".join(files))
    print(f"已核对 {output} 中的 {len(files)} 个文件")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="源码目录")
    parser.add_argument("output", type=Path, help="新建的 ZIP 文件")
    parser.add_argument("files", nargs="+", help="相对源码目录的文件清单")
    args = parser.parse_args()
    pack(args.source, args.output, args.files)
