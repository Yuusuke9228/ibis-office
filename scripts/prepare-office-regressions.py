# SPDX-License-Identifier: AGPL-3.0-only
"""Build public regression inputs in a fresh directory, never over private files."""
from pathlib import Path
import datetime as dt
import io
import json
import subprocess
import sys
import tempfile

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID
from docx import Document
from docx.shared import Inches
from msoffcrypto.format.ooxml import OOXMLFile
import olefile
from openpyxl import Workbook
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches as SlideInches


def certificates(folder):
    def issue(name, issuer=None, expired=False):
        key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        subject = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "Fixture " + name)])
        parent, signer = issuer or (subject, key)
        cert = (x509.CertificateBuilder()
                .subject_name(subject).issuer_name(parent)
                .public_key(key.public_key()).serial_number(x509.random_serial_number())
                .not_valid_before(dt.datetime(2020, 1, 1))
                .not_valid_after(dt.datetime(2021 if expired else 2040, 1, 1))
                .add_extension(x509.BasicConstraints(ca=issuer is None, path_length=None), True)
                .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), False)
                .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(signer.public_key()), False)
                .sign(signer, hashes.SHA256()))
        (folder / (name + ".der")).write_bytes(cert.public_bytes(serialization.Encoding.DER))
        return subject, key

    root = issue("root")
    issue("valid", root)
    issue("expired", root, True)
    issue("self-signed")


def workbook(source, folder):
    # Retain Excel's BIFF5 records, removing author data before publication.
    data = source.read_bytes()
    with olefile.OleFileIO(io.BytesIO(data)) as file:
        meta = file.get_metadata()
        for author in (meta.author, meta.last_saved_by):
            if author:
                for token in (author, author.decode("cp932").encode("utf-16le")):
                    data = data.replace(token, b" " * len(token))
    (folder / "xls-biff5-sales.xls").write_bytes(data)


def documents(folder, tmp, office):
    def convert(source, fmt):
        subprocess.run([office, "-env:UserInstallation=" + (tmp / "profile").as_uri(),
                        "--headless", "--convert-to", fmt, "--outdir", str(folder),
                        str(source)], check=True)
        assert source.with_suffix("." + fmt).exists()

    def protect(source, dest):
        with source.open("rb") as src, (folder / dest).open("xb") as dst:
            OOXMLFile(src).encrypt("test-data", dst)

    picture = tmp / "bars.png"
    image = Image.new("RGB", (160, 100), "white")
    for index, height in enumerate([32, 67, 45, 80]):
        x = 10 + index * 36
        ImageDraw.Draw(image).rectangle((x, 92-height, x+24, 92), fill="#106790")
    image.save(picture)
    doc = Document()
    doc.core_properties.author = "Fixture"
    doc.core_properties.last_modified_by = "Fixture"
    doc.sections[0].header.paragraphs[0].text = "Quarterly report"
    doc.sections[0].footer.paragraphs[0].text = "End of report"
    doc.settings.odd_and_even_pages_header_footer = True
    doc.sections[0].even_page_header.paragraphs[0].text = "Even page"
    doc.sections[0].even_page_footer.paragraphs[0].text = "Even footer"
    doc.add_paragraph("売上報告")
    report = folder / "docx-report.docx"
    doc.save(report)
    protect(report, "docx-encrypted.docx")
    convert(report, "doc")
    doc.add_picture(str(picture), width=Inches(2))
    doc.save(folder / "docx-paste-source.docx")

    slides = Presentation()
    slides.core_properties.author = "Fixture"
    slides.core_properties.last_modified_by = "Fixture"
    for title in ("Plan", "Results"):
        slide = slides.slides.add_slide(slides.slide_layouts[5])
        slide.shapes.title.text = title
        slide.shapes.add_picture(str(picture), SlideInches(1), SlideInches(2))
    deck = folder / "pptx-plan.pptx"
    slides.save(deck)
    convert(deck, "ppt")
    book = Workbook()
    book.active.append(["Item", "Units"])
    book.active.append(["Apples", 4])
    book.save(tmp / "sales.xlsx")
    protect(tmp / "sales.xlsx", "xlsx-encrypted.xlsx")


if __name__ == "__main__":
    source, dest, office = sys.argv[1:]
    folder = Path(dest).resolve()
    folder.mkdir()
    workbook(Path(source), folder)
    certificates(folder)
    with tempfile.TemporaryDirectory() as work:
        documents(folder, Path(work), office)
    package = {"name": "example-crate", "version": "1.0.0"}
    scan = {"results": [{"source": {"path": "Cargo.lock", "type": "lockfile"},
                         "packages": [{"package": dict(package, ecosystem="crates.io"),
                                       "vulnerabilities": [{"id": "EXAMPLE-001"}]}]}]}
    bom = {"bomFormat": "CycloneDX", "specVersion": "1.5", "version": 1,
           "components": [dict(package, type="library", purl="pkg:cargo/example-crate@1.0.0")]}
    for name, value in [("old.osv.json", scan), ("old.cdx.json", bom)]:
        (folder / name).write_text(json.dumps(value, indent=2) + "\n")
