# Public Office regression inputs

These are small, independently prepared examples. They are not copies of
the private editing, SBOM or trust corpora. The tests still use the
original paths if present. Set `IBIS_REQUIRE_FIXTURES=1` to require the
originals. An unreadable original is a failure.

## Reproduction

Use a fresh working directory for the output. On Japanese Windows with
Excel installed, run the following from the repository root.

```powershell
.\scripts\capture-biff5.ps1 -OutputPath "$PWD\sales.xls"
.\scripts\test-vba-opentext.ps1
```

The raw BIFF5 output may contain Office account metadata. Do not commit
it. Transfer it privately to the generation machine. The script below
blanks author strings before writing the public copy. Inspect metadata
before sharing a new capture. The BIFF5 workbook contains actual Excel
formulas and cached totals. Its Book stream, formats, text and alignment
are tested by the original reader assertions.

For example, with Python 3.9 and LibreOffice on macOS, use a virtual
environment and run these commands from the repository root.

```sh
python3 -m pip install cryptography==51.0.1 python-docx==1.2.0 python-pptx==1.0.2 msoffcrypto-tool==5.4.2 openpyxl==3.1.5 olefile==0.47 Pillow==11.3.0
python3 scripts/prepare-office-regressions.py sales.xls target/new-examples /Applications/LibreOffice.app/Contents/MacOS/soffice
```

The generator creates a report with distinct odd and even headers and
footers, a picture document, a two-slide deck with pictures, legacy
documents, protected packages (test password `test-data`), two package
inventory examples and a private test PKI. The DER files contain only
public certificates. Never install them in a trust store. The private
keys are ephemeral and the certificates, encryption randomness and
Office metadata make regenerated files differ byte for byte.

The separate `opentext.tsv` table supplies decimal input bytes, text and
error numbers to both Windows Excel and the Rust regression. It is
versioned separately from the generated files. Use Windows PowerShell
with the Japanese ANSI code page (932) for this comparison.
