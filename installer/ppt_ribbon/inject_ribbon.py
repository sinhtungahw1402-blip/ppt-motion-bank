"""
Tự động nhúng customUI14.xml vào tệp PowerPoint Add-in (.ppam hoặc .pptm)
mà không cần cài đặt thêm phần mềm Office RibbonX Editor bên ngoài.

Cách dùng:
    python inject_ribbon.py MotionBank_raw.ppam MotionBank.ppam
"""

from __future__ import annotations

import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

RIBBON_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
RIBBON_TARGET = "customUI/customUI14.xml"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def inject_custom_ui(source_ppam: Path, output_ppam: Path, xml_path: Path) -> None:
    if not source_ppam.exists():
        raise FileNotFoundError(f"Không tìm thấy file nguồn: {source_ppam}")
    if not xml_path.exists():
        raise FileNotFoundError(f"Không tìm thấy file XML: {xml_path}")

    xml_bytes = xml_path.read_bytes()
    ET.fromstring(xml_bytes)  # Kiểm tra cú pháp XML trước khi nhúng

    temp_out = output_ppam.with_suffix(".tmp.zip")
    ET.register_namespace("", RELS_NS)

    with zipfile.ZipFile(source_ppam, "r") as zin, zipfile.ZipFile(
        temp_out, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        rels_written = False

        for item in zin.infolist():
            if item.filename == RIBBON_TARGET:
                continue  # Ghi đè bằng bản customUI14.xml mới nhất

            data = zin.read(item.filename)

            if item.filename == "_rels/.rels":
                root = ET.fromstring(data)
                existing = [
                    rel
                    for rel in root.findall(f"{{{RELS_NS}}}Relationship")
                    if rel.attrib.get("Type") == RIBBON_REL_TYPE
                ]
                if not existing:
                    used_ids = {
                        rel.attrib.get("Id", "")
                        for rel in root.findall(f"{{{RELS_NS}}}Relationship")
                    }
                    new_id = "rIdMotionBankUI"
                    suffix = 1
                    while new_id in used_ids:
                        new_id = f"rIdMotionBankUI{suffix}"
                        suffix += 1
                    ET.SubElement(
                        root,
                        f"{{{RELS_NS}}}Relationship",
                        {
                            "Id": new_id,
                            "Type": RIBBON_REL_TYPE,
                            "Target": RIBBON_TARGET,
                        },
                    )
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                rels_written = True

            zout.writestr(item, data)

        if not rels_written:
            raise RuntimeError("File .ppam nguồn không có _rels/.rels hợp lệ.")

        zout.writestr(RIBBON_TARGET, xml_bytes)

    shutil.move(str(temp_out), str(output_ppam))
    print(f"[OK] Đã nhúng customUI14.xml thành công vào: {output_ppam}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Cách dùng: python inject_ribbon.py <input.ppam> <output.ppam>")
        sys.exit(1)

    script_dir = Path(__file__).resolve().parent
    inject_custom_ui(
        source_ppam=Path(sys.argv[1]),
        output_ppam=Path(sys.argv[2]),
        xml_path=script_dir / "customUI14.xml",
    )
