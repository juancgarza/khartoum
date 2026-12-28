"""Shared file checks for the Linux, offline and standalone local agent releases."""
import hashlib
from pathlib import Path
import posixpath
import re
import struct
import zipfile

ROOT = Path(__file__).resolve().parents[1]


def digest(data):
    return hashlib.sha256(data).hexdigest()


def source_bytes(name):
    path = ROOT / name
    if path.is_symlink() or path.resolve() != path or not path.is_file():
        raise ValueError(f"Missing or linked input {path}")
    data = path.read_bytes()
    if name in ("khartoum/khartoum", "vault/vault"):
        if data[:6] != b"\x7fELF\x02\x01" or struct.unpack_from("<H", data, 18)[0] != 62:
            raise ValueError(f"{name} must be an x86-64 Linux executable")
    return data


def contents(items):
    entries = {name: source_bytes(name) for name in items}
    if len(entries) != len(items):
        raise ValueError("Duplicate archive member")
    # Keep the private workspace link in the owner's checkout only.
    doc = "khartoum/design/README.md"
    if doc in entries:
        text = entries[doc].decode().splitlines()
        text[2] = "Open the [local sandbox](review/play.html). It uses the same self-contained HTML as frame 01."
        entries[doc] = ("\n".join(text) + "\n").encode()
    for name, data in entries.items():
        if (b"app.standardartifacts.com/" + b"boards/") in data or str(ROOT).encode() in data:
            raise ValueError(f"Local reference in {name}")
    return entries


def prepare_guides(entries, *, blood_license="blood-license.txt"):
    """Resolve upstream notices, then check that local guide links can be followed."""
    notice = "licenses/blood-dependencies.md"
    if notice in entries:
        entries[notice] = (entries[notice].replace(b"](../vault/blood-license.txt)", b"](LICENSE)")
                           .replace(b"](LICENSE)", b"](" + blood_license.encode() + b")")
                           .replace(b"](UNICODE-LICENSE.txt)", b"](blood-unicode.txt)"))
    files = set(entries)
    for name in entries:
        files.update(p.as_posix() for p in Path(name).parents)
    for doc, data in entries.items():
        if not doc.endswith(".md"):
            continue
        # A number format such as [Red](0.00) inside a code block isn't a link.
        text = re.sub(r"^```[^\n]*\n.*?^```[ \t]*$", "", data.decode(), flags=re.M | re.S)
        for link in re.findall(r"\]\(([^)\s]+)\)", text):
            target = link.split("#", 1)[0]
            if not target or re.match(r"[a-zA-Z][a-zA-Z0-9+.-]*:", target):
                continue
            dest = posixpath.normpath(posixpath.join(posixpath.dirname(doc), target))
            if dest not in files:
                raise ValueError(f"Missing archive link from {doc} to {link}")


def manifest(entries):
    return "".join(f"{digest(data)}  {name}\n" for name, data in sorted(entries.items())).encode()


def web_archive(path, entries):
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in sorted(entries.items()):
            member = zipfile.ZipInfo(name)
            member.external_attr = 0o100644 << 16
            archive.writestr(member, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
    with zipfile.ZipFile(path) as archive:
        if any(archive.read(name) != data for name, data in entries.items()):
            raise ValueError("Site verification failed")
    print(f"Packed and verified {len(entries)} files in {path.name}")
