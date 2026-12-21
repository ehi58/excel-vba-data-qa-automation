"""Build xl/vbaProject.bin from the .bas files in src/, without Excel.

Uses the ms_ovba package for the project structure. Its compression package corrupts
some streams, so this swaps in ovba_compress.compress, which follows MS-OVBA 2.4.1.
"""
from __future__ import annotations

import os
import shutil
import tempfile
import uuid
from pathlib import Path

import ms_ovba
from ms_ovba.Models.Entities.doc_module import DocModule
from ms_ovba.Models.Entities.reference import Reference
from ms_ovba.Models.Entities.reference_registered import ReferenceRegistered
from ms_ovba.Models.Entities.std_module import StdModule
from ms_ovba.Models.Fields.libid_reference import LibidReference
from ms_ovba.Views.project_ole_file import ProjectOleFile
from ms_ovba.vbaProject import VbaProject

from ovba_compress import patch_ms_ovba

patch_ms_ovba()

BLANK = Path(ms_ovba.__file__).parent / "blank_files"
SHEET_GUID = uuid.UUID("0002082000000000C000000000000046")
WORKBOOK_GUID = uuid.UUID("0002081900000000C000000000000046")


def build_vba_project(bas_files: list[Path], sheet_codenames: list[str], out_path: Path,
                      project_id: str = "{3B9C7A51-2F0D-4C8E-9A61-5D2E8B7F4C10}") -> None:
    tmp = Path(tempfile.mkdtemp())
    cwd = os.getcwd()
    try:
        os.chdir(tmp)
        project = VbaProject()
        project.project_id = project_id

        book = tmp / "ThisWorkbook.cls"
        shutil.copy(BLANK / "ThisWorkbook.cls", book)
        module = DocModule("ThisWorkbook")
        module.add_file(str(book))
        module.add_guid(WORKBOOK_GUID)
        module.normalize_file()
        project.add_module(module)

        template = (BLANK / "Sheet1.cls").read_bytes()
        for code in sheet_codenames:
            path = tmp / f"{code}.cls"
            path.write_bytes(template.replace(b'"Sheet1"', f'"{code}"'.encode()))
            module = DocModule(code)
            module.add_file(str(path))
            module.add_guid(SHEET_GUID)
            module.normalize_file()
            project.add_module(module)

        for bas in bas_files:
            text = Path(bas).read_text()
            if not text.isascii():
                raise ValueError(f"{bas} has non-ASCII characters; VBA source must be plain ASCII")
            path = tmp / Path(bas).name
            path.write_text(text)
            module = StdModule(Path(bas).stem)
            module.add_file(str(path))
            module.normalize_file()
            project.add_module(module)

        stdole = ReferenceRegistered(LibidReference(
            uuid.UUID("0002043000000000C000000000000046"), "2.0", "0",
            "C:\\Windows\\System32\\stdole2.tlb", "OLE Automation"))
        office = ReferenceRegistered(LibidReference(
            uuid.UUID("2DF8D04C5BFA101BBDE500AA0044DE52"), "2.0", "0",
            r"C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL",
            "Microsoft Office 16.0 Object Library"))
        project.add_reference(Reference(stdole, "stdole"))
        project.add_reference(Reference(office, "Office"))
        ProjectOleFile.write_file(project)
        shutil.copy(tmp / "vbaProject.bin", out_path)
    finally:
        os.chdir(cwd)
        shutil.rmtree(tmp, ignore_errors=True)
