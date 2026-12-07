"""Build the SpellNumber VBA module into a desktop Excel add-in."""

from argparse import ArgumentParser
from contextlib import chdir
from datetime import timedelta
from io import BytesIO
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from unittest.mock import patch
from uuid import UUID
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

import ms_ovba
import ms_ovba.vbaProject as vba_project_module
from ms_dtyp.filetime import Filetime
from ms_ovba.Models.Entities.doc_module import DocModule
from ms_ovba.Models.Entities.reference import Reference
from ms_ovba.Models.Entities.reference_registered import ReferenceRegistered
from ms_ovba.Models.Entities.std_module import StdModule
from ms_ovba.Models.Fields.libid_reference import LibidReference
from ms_ovba.Views.project_ole_file import ProjectOleFile
from ms_ovba.vbaProject import VbaProject
from ms_ovba_compression.ms_ovba import MsOvba
from olefile import OleFileIO


SOURCE_PATH = Path(__file__).resolve().parent / "SpellNumberFunctions.bas"
COPY_TOKEN_LAYOUT = MsOvba.copytoken_help
SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006"
CONTENT = "application/vnd.openxmlformats-officedocument"
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
PARTS = {
    "[Content_Types].xml": f"""<Types xmlns="{PACKAGE}/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.addin.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CONTENT}.spreadsheetml.worksheet+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>""",
    "_rels/.rels": f"""<Relationships xmlns="{PACKAGE}/relationships">
  <Relationship Id="rId1" Type="{OFFICE}/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="{PACKAGE}/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>""",
    "docProps/core.xml": f"""<cp:coreProperties xmlns:cp="{PACKAGE}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>SpellNumber</dc:title>
  <dc:description>Converts numeric amounts to English words and hundredths.</dc:description>
</cp:coreProperties>""",
    "xl/workbook.xml": f"""<workbook xmlns="{SPREADSHEET}" xmlns:r="{OFFICE}/relationships">
  <workbookPr codeName="ThisWorkbook"/>
  <bookViews><workbookView visibility="veryHidden"/></bookViews>
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>""",
    "xl/_rels/workbook.xml.rels": f"""<Relationships xmlns="{PACKAGE}/relationships">
  <Relationship Id="rId1" Type="{OFFICE}/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>""",
    "xl/worksheets/sheet1.xml": f"""<worksheet xmlns="{SPREADSHEET}">
  <sheetPr codeName="Sheet1"/>
  <sheetData/>
</worksheet>""",
}


class ProjectFiletime(Filetime):
    @classmethod
    def from_msfiletime(cls, filetime: int) -> Filetime:
        # Windows cannot convert the 1601 epoch using a POSIX timestamp.
        return cls(1601, 1, 1) + timedelta(microseconds=filetime // 10)


def copy_token_layout(position: int) -> dict:
    # The encoded length is stored as length minus three in the low bits.
    layout = COPY_TOKEN_LAYOUT(position)
    layout["maxLength"] = layout["lengthMask"] + 3
    return layout


def compile_project() -> bytes:
    with patch.object(vba_project_module, "Filetime", ProjectFiletime):
        project = VbaProject()
    project.project_id = "{EC15B3D2-530C-43EE-BB26-BC174E8A9624}"
    project.include_projectwm()
    blank_files = Path(ms_ovba.__file__).parent / "blank_files"
    for name, class_id in (
        ("Sheet1", "00020820-0000-0000-C000-000000000046"),
        ("ThisWorkbook", "00020819-0000-0000-C000-000000000046"),
    ):
        filename = f"{name}.cls"
        copyfile(blank_files / filename, filename)
        module = DocModule(name)
        module.add_file(filename)
        module.add_guid(UUID(class_id))
        module.normalize_file()
        project.add_module(module)

    module = StdModule(SOURCE_PATH.stem)
    copyfile(SOURCE_PATH, SOURCE_PATH.name)
    module.add_file(SOURCE_PATH.name)
    module.normalize_file()
    project.add_module(module)

    automation = LibidReference(
        UUID("00020430-0000-0000-C000-000000000046"),
        "2.0", "0", r"C:\Windows\System32\stdole2.tlb", "OLE Automation",
    )
    project.add_reference(Reference(ReferenceRegistered(automation), "stdole"))
    with patch.object(MsOvba, "copytoken_help", staticmethod(copy_token_layout)):
        ProjectOleFile.write_file(project)
    return Path("vbaProject.bin").read_bytes()


def unpack_source(module: bytes) -> str:
    if module[:1] != b"\x01":
        raise ValueError("Invalid VBA compressed stream signature.")
    source = bytearray()
    offset = 1
    while offset < len(module):
        header = int.from_bytes(module[offset:offset + 2], "little")
        end = offset + (header & 0x0FFF) + 3
        if end > len(module) or header & 0x7000 != 0x3000:
            raise ValueError("Invalid VBA compressed chunk header.")
        if header & 0x8000:
            source.extend(MsOvba().decompress(b"\x01" + module[offset:end]))
        else:
            source.extend(module[offset + 2:end])
        offset = end
    return source.rstrip(b"\x00").decode("cp1252")


def verify_addin(path: Path) -> None:
    with ZipFile(path) as archive:
        if archive.testzip() is not None:
            raise ValueError("The add-in contains a damaged ZIP member.")
        for part in PARTS:
            ElementTree.fromstring(archive.read(part))
        project_bytes = archive.read("xl/vbaProject.bin")

    with OleFileIO(BytesIO(project_bytes)) as project:
        for part in ("PROJECT", "PROJECTwm", "VBA/dir", "VBA/Sheet1", "VBA/ThisWorkbook"):
            if not project.exists(part):
                raise ValueError(f"Missing VBA project stream: {part}")
        module = project.openstream(["VBA", SOURCE_PATH.stem]).read()
    actual = unpack_source(module).splitlines()
    expected = SOURCE_PATH.read_text(encoding="ascii").splitlines()
    if actual != expected:
        raise ValueError("The packaged VBA module differs from its source.")


def main() -> None:
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=Path("dist/SpellNumber.xlam"))
    output = parser.parse_args().output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)

    with TemporaryDirectory(dir=output.parent) as scratch:
        with chdir(scratch):
            project = compile_project()
        candidate = Path(scratch) / "SpellNumber.xlam"
        with ZipFile(candidate, "w", ZIP_DEFLATED) as archive:
            for path, xml in PARTS.items():
                archive.writestr(path, XML + xml)
            archive.writestr("xl/vbaProject.bin", project)
        verify_addin(candidate)
        candidate.replace(output)
    print(f"Built and inspected {output}")


if __name__ == "__main__":
    main()
