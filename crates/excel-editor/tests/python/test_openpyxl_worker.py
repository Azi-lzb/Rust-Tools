import hashlib
import importlib.util
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile
from unittest.mock import patch
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles import Font

WORKER = Path(__file__).resolve().parents[2] / "python" / "openpyxl_worker.py"


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def worker_request(plan, output):
    return {
        "schema_version": 1,
        "request_id": plan["request_id"],
        "format": "xlsx",
        "input": plan["input"],
        "output": str(output),
        "plan": plan,
    }


def load_worker(path=WORKER):
    spec = importlib.util.spec_from_file_location("openpyxl_worker_module", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def run_worker(plan, output):
    request = output.with_suffix(".request.json")
    response = output.with_suffix(".response.json")
    request.write_text(json.dumps(worker_request(plan, output)), encoding="utf-8")
    process = subprocess.run(
        [sys.executable, "-I", str(WORKER), "--request", str(request), "--response", str(response)],
        capture_output=True,
        text=True,
        timeout=30,
    )
    return process, json.loads(response.read_text(encoding="utf-8"))


def operation(kind, **values):
    return {"operation": kind, **values}


class OpenpyxlWorkerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="openpyxl-worker-test-")
        self.root = Path(self.temp.name)
        self.source = self.root / "source.xlsx"
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.title = "Data"
        sheet["A1"] = "before"
        sheet["B1"] = 3
        sheet["C2"] = '=A1&"!"'
        sheet.merge_cells("D1:E1")
        sheet["D1"] = "merged"
        sheet["A1"].comment = openpyxl.comments.Comment("old note", "tester")
        sheet["B2"].comment = openpyxl.comments.Comment("retain note", "tester")
        book.create_sheet("Notes")["A1"] = "keep"
        book.create_sheet("DeleteMe")
        book.save(self.source)
        self.import_source = self.root / "import.xlsx"
        imported = openpyxl.Workbook()
        src = imported.active
        src.title = "Source"
        src["A1"] = "imported"
        src["B1"] = 9
        src["A1"].font = Font(bold=True)
        src["A1"].comment = openpyxl.comments.Comment("copied note", "source-author")
        src["C1"] = "=1+1"
        src.merge_cells("A2:B2")
        src["A2"] = "merged import"
        src.row_dimensions[1].height = 25
        src.column_dimensions["A"].width = 22
        imported.save(self.import_source)
        self._add_formula_cache(self.import_source, "xl/worksheets/sheet1.xml", "C1", "2")

    def test_whitespace_repair_preserves_multiple_text_nodes_in_order(self):
        worker = load_worker()
        part = "xl/sharedStrings.xml"
        candidate = self.root / "candidate.xlsx"
        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        space = "{http://www.w3.org/XML/1998/namespace}space"
        texts = '<si><t> x</t></si><si><t>y </t></si><si><t xml:space="preserve"> z </t></si><si><t>plain</t></si>'
        with zipfile.ZipFile(candidate, "w") as archive:
            archive.writestr(part, f'<sst xmlns="{ns}">{texts * 512}</sst>')

        worker._preserve_significant_string_whitespace(candidate)
        with zipfile.ZipFile(candidate) as archive:
            strings = ET.fromstring(archive.read(part))
        actual = [(element.text, element.get(space)) for element in strings.iter(f"{{{ns}}}t")]
        expected = [(" x", "preserve"), ("y ", "preserve"), (" z ", "preserve"), ("plain", None)]
        self.assertEqual(actual, expected * 512)

    def test_import_operations_reuse_source_views_within_request(self):
        import importlib.util
        from unittest.mock import patch
        spec = importlib.util.spec_from_file_location("worker_import_cache_test", WORKER)
        worker = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(worker)
        target = openpyxl.Workbook()
        target.active.title = "Target"
        sources = {}
        try:
            with patch.object(openpyxl, "load_workbook", wraps=openpyxl.load_workbook) as load:
                for row in (1, 2):
                    worker._apply_operation(target, None, operation(
                        "import_range", source_workbook=str(self.import_source),
                        source_sheet="Source", source_range="A1:B1",
                        target_sheet="Target", target_start=f"A{row}",
                        copy_values=True, copy_formulas=False, style_mode="none",
                    ), import_sources=sources)
                self.assertEqual(load.call_count, 2)
                self.assertEqual(len(sources), 1)
                self.assertEqual(target["Target"]["A1"].value, "imported")
                self.assertEqual(target["Target"]["B2"].value, 9)
        finally:
            target.close()
            for views in sources.values():
                for book in views:
                    book.close()

    @staticmethod
    def _add_formula_cache(path, part_name, address, value):
        replacement = path.with_name(path.stem + ".cached.xlsx")
        with zipfile.ZipFile(path, "r") as original, zipfile.ZipFile(replacement, "w", zipfile.ZIP_DEFLATED) as patched:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == part_name:
                    root = ET.fromstring(data)
                    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                    cell = root.find(f".//{{{main_ns}}}c[@r='{address}']")
                    formula = cell.find(f"{{{main_ns}}}f")
                    if formula is None:
                        raise AssertionError("expected formula cell")
                    cached_value = cell.find(f"{{{main_ns}}}v")
                    if cached_value is None:
                        cached_value = ET.SubElement(cell, f"{{{main_ns}}}v")
                    cached_value.text = value
                    ET.register_namespace("", main_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                patched.writestr(item, data)
        replacement.replace(path)

    @staticmethod
    def _add_cell_metadata(path, address):
        replacement = path.with_name(path.stem + ".metadata.xlsx")
        main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        content_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
        content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
        metadata_xml = (
            f'<metadata xmlns="{main_ns}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
            '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" '
            'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
            'clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
            '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3">'
            '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
            '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'
        ).encode("utf-8")
        with zipfile.ZipFile(path, "r") as original, zipfile.ZipFile(
            replacement, "w", zipfile.ZIP_DEFLATED
        ) as patched:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(data)
                    cell = root.find(f".//{{{main_ns}}}c[@r='{address}']")
                    if cell is None:
                        raise AssertionError("expected metadata cell")
                    cell.set("cm", "1")
                    ET.register_namespace("", main_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                elif item.filename == "xl/_rels/workbook.xml.rels":
                    root = ET.fromstring(data)
                    ET.SubElement(root, f"{{{rel_ns}}}Relationship", {
                        "Id": "rIdMetadata", "Type": rel_type, "Target": "metadata.xml"
                    })
                    ET.register_namespace("", rel_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                elif item.filename == "[Content_Types].xml":
                    root = ET.fromstring(data)
                    ET.SubElement(root, f"{{{content_ns}}}Override", {
                        "PartName": "/xl/metadata.xml", "ContentType": content_type
                    })
                    ET.register_namespace("", content_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                elif item.filename == "xl/workbook.xml":
                    root = ET.fromstring(data)
                    extension_list = ET.SubElement(root, f"{{{main_ns}}}extLst")
                    extension = ET.SubElement(extension_list, f"{{{main_ns}}}ext", {"uri": "urn:worker-test:calc-features"})
                    ET.SubElement(extension, "{urn:worker-test:calc-features}feature", {"name": "retained"})
                    ET.register_namespace("", main_ns)
                    ET.register_namespace("xcalcf", "urn:worker-test:calc-features")
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                patched.writestr(item, data)
            patched.writestr("xl/metadata.xml", metadata_xml)
        replacement.replace(path)

    @staticmethod
    def _add_unstyled_column_range(path):
        replacement = path.with_name(path.stem + ".column-range.xlsx")
        with zipfile.ZipFile(path, "r") as original, zipfile.ZipFile(
            replacement, "w", zipfile.ZIP_DEFLATED
        ) as patched:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    marker = b"<sheetData>"
                    fragment = b'<cols><col min="1" max="3" width="12.25" customWidth="1"/></cols>'
                    if data.count(marker) != 1:
                        raise AssertionError("expected one sheetData opening tag")
                    data = data.replace(marker, fragment + marker, 1)
                patched.writestr(item, data)
        replacement.replace(path)

    @staticmethod
    def _add_calculation_chain(path):
        replacement = path.with_name(path.stem + ".calc-chain.xlsx")
        relationship_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
        content_types_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
        calc_chain_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain"
        calc_chain_content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
        calc_chain = (
            b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b'<c r="C2" i="1"/></calcChain>'
        )
        with zipfile.ZipFile(path, "r") as original, zipfile.ZipFile(
            replacement, "w", zipfile.ZIP_DEFLATED
        ) as patched:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == "xl/_rels/workbook.xml.rels":
                    root = ET.fromstring(data)
                    ET.SubElement(root, f"{{{relationship_ns}}}Relationship", {
                        "Id": "rIdCalcChain", "Type": calc_chain_type, "Target": "calcChain.xml"
                    })
                    ET.register_namespace("", relationship_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                elif item.filename == "[Content_Types].xml":
                    root = ET.fromstring(data)
                    ET.SubElement(root, f"{{{content_types_ns}}}Override", {
                        "PartName": "/xl/calcChain.xml", "ContentType": calc_chain_content_type
                    })
                    ET.register_namespace("", content_types_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                patched.writestr(item, data)
            patched.writestr("xl/calcChain.xml", calc_chain)
        replacement.replace(path)

    def tearDown(self):
        self.temp.cleanup()

    def base_plan(self, output, operations):
        return {
            "request_id": "worker-test-1",
            "input": str(self.source),
            "output": str(output),
            "format": "xlsx",
            "workbook": {"format": "xlsx", "inventory_complete": True, "features_present": []},
            "operations": operations,
            "preserve": [],
        }

    def test_batch_modifies_one_workbook_and_preserves_supported_structures(self):
        output = self.root / "candidate.xlsx"
        source_hash = digest(self.source)
        import_hash = digest(self.import_source)
        operations = [
            operation("set_cell_value", sheet="Data", cell="A1", value={"type": "decimal", "value": "12.75"}),
            operation("set_formula_text", sheet="Data", cell="B3", formula="=A1*2"),
            operation("set_comment", sheet="Data", cell="A1", text="new note", author="worker"),
            operation("set_column_width", sheet="Data", column_index=2, width=18.5),
            operation("set_row_height", sheet="Data", row_index=3, height=27.0),
            operation("set_cell_fill_color", sheet="Data", cell="A1", argb="FF112233"),
            operation("set_page_settings", sheet="Data", settings={
                "orientation": "landscape", "fit_to_page": True, "fit_to_width": 1,
                "fit_to_height": 0, "clear_scale": True, "paper_size": 9,
                "print_area": "A1:E3", "horizontal_centered": True,
                "vertical_centered": False, "footer": "&P",
            }),
            operation("copy_range", source_sheet="Data", source_range="A1:B1",
                      target_sheet="Data", target_start="H5", copy_values=True,
                      copy_formulas=False, copy_styles=True, copy_comments=True),
            operation("import_range", source_workbook=str(self.import_source), source_sheet="Source",
                      source_range="A1:C2", target_sheet="Data", target_start="J1",
                      copy_values=True, copy_formulas=True, style_mode="full", copy_comments=True,
                      copy_merges=True, copy_row_heights=True, copy_column_widths=True,
                      copy_row_hidden=False, copy_column_hidden=False, copy_outline_levels=False,
                      copy_all_row_dimensions=False, copy_all_column_dimensions=False,
                      materialize_blank_cells=True, hide_zero=False),
            operation("set_workbook_calculation_properties", full_calc_on_load=True, force_full_calc=True),
            operation("rename_sheet", old_name="Notes", new_name="Information"),
            operation("create_sheet", name="Generated"),
            operation("create_sheet_at", name="History", index=0),
            operation("set_freeze_panes", sheet="History", cell="A2"),
            operation("set_auto_filter", sheet="History", range="A1:M2"),
            operation("delete_sheet", name="DeleteMe"),
        ]
        plan = self.base_plan(output, operations)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertEqual(response["operation_count"], len(operations))
        self.assertEqual(response["input_sha256_before"], response["input_sha256_after"])
        self.assertEqual(digest(self.source), source_hash)
        self.assertEqual(digest(self.import_source), import_hash)

        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved.sheetnames, ["History", "Data", "Information", "Generated"])
        self.assertEqual(saved["History"].freeze_panes, "A2")
        self.assertEqual(saved["History"].auto_filter.ref, "A1:M2")
        sheet = saved["Data"]
        self.assertEqual(sheet["A1"].value, 12.75)
        self.assertEqual(sheet["B3"].value, "=A1*2")
        self.assertEqual(sheet["C2"].value, '=A1&"!"')
        self.assertEqual(sheet["A1"].comment.text, "new note")
        self.assertEqual(sheet["B2"].comment.text, "retain note")
        self.assertEqual(sheet["A1"].fill.fgColor.rgb, "FF112233")
        self.assertAlmostEqual(sheet.column_dimensions["B"].width, 18.5)
        self.assertAlmostEqual(sheet.row_dimensions[3].height, 27.0)
        self.assertEqual(sheet.print_area, "'Data'!$A$1:$E$3")
        self.assertEqual(sheet.page_setup.orientation, "landscape")
        self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(sheet.oddFooter.center.text, "&P")
        self.assertEqual(sheet["H5"].value, 12.75)
        self.assertEqual(sheet["I5"].value, 3)
        self.assertEqual(sheet["H5"].comment.text, "new note")
        self.assertEqual(sheet["J1"].value, "imported")
        self.assertTrue(sheet["J1"].font.bold)
        self.assertEqual(sheet["J1"].comment.text, "copied note")
        self.assertEqual(sheet["L1"].value, "=1+1")
        self.assertTrue(saved.calculation.fullCalcOnLoad)
        self.assertTrue(saved.calculation.forceFullCalc)
        self.assertIn("J2:K2", {item.coord for item in sheet.merged_cells.ranges})
        self.assertAlmostEqual(sheet.row_dimensions[1].height, 25)
        self.assertAlmostEqual(sheet.column_dimensions["J"].width, 22)
        saved.close()

    def test_sheet_rename_rewrites_direct_formula_and_defined_name_references(self):
        from openpyxl.workbook.defined_name import DefinedName

        source = self.root / "rename-source.xlsx"
        book = openpyxl.Workbook()
        old = book.active
        old.title = "Old Sheet"
        old["A1"] = 7
        data = book.create_sheet("Data")
        data["A1"] = 9
        summary = book.create_sheet("Summary")
        summary["A1"] = "='Old Sheet'!A1"
        summary["A2"] = "=Data!A1"
        summary["A3"] = '="Old Sheet!A1"'
        book.defined_names.add(
            DefinedName("LookupRange", attr_text="'Old Sheet'!$A$1")
        )
        book.save(source)
        book.close()
        self.source = source
        output = self.root / "rename-output.xlsx"
        plan = self.base_plan(
            output, [operation("rename_sheet", old_name="Old Sheet", new_name="New Sheet")]
        )

        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved["Summary"]["A1"].value, "='New Sheet'!A1")
        self.assertEqual(saved["Summary"]["A2"].value, "=Data!A1")
        self.assertEqual(saved["Summary"]["A3"].value, '="Old Sheet!A1"')
        self.assertEqual(
            saved.defined_names["LookupRange"].attr_text, "'New Sheet'!$A$1"
        )
        saved.close()

    def test_sheet_rename_chain_rewrites_quoted_and_case_variant_references_once(self):
        from openpyxl.workbook.defined_name import DefinedName

        source = self.root / "chain-source.xlsx"
        book = openpyxl.Workbook()
        book.active.title = "A"
        book.active["A1"] = 7
        book.create_sheet("B")["A1"] = 9
        summary = book.create_sheet("Summary")
        summary["A1"] = "='B'!A1"
        summary["A2"] = "=a!A1"
        summary["A3"] = '="B!A1"'
        book.defined_names.add(DefinedName("LookupRange", attr_text="'b'!$A$1"))
        book.save(source)
        book.close()
        self.source = source
        source_hash = digest(source)
        output = self.root / "chain-output.xlsx"
        plan = self.base_plan(output, [
            operation("rename_sheet", old_name="A", new_name="RenamedA"),
            operation("rename_sheet", old_name="B", new_name="A"),
        ])
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved.sheetnames, ["RenamedA", "A", "Summary"])
        self.assertEqual(saved["Summary"]["A1"].value, "=A!A1")
        self.assertEqual(saved["Summary"]["A2"].value, "=RenamedA!A1")
        self.assertEqual(saved["Summary"]["A3"].value, '="B!A1"')
        self.assertEqual(saved.defined_names["LookupRange"].attr_text, "A!$A$1")
        saved.close()
        self.assertEqual(digest(source), source_hash)

    def test_sheet_rename_rejects_case_variant_indirect_selector_before_output(self):
        for formula in ['=INDIRECT($H$21&"!A1")', '=INDIRECT(\'summary\'!$H$21&"!A1")', '=INDIRECT("\'old sheet\'!A1")']:
            with self.subTest(formula=formula):
                source = self.root / "case-indirect.xlsx"
                book = openpyxl.Workbook()
                book.active.title = "Old Sheet"
                summary = book.create_sheet("Summary")
                summary["H21"] = "old sheet"
                summary["A1"] = formula
                book.save(source)
                book.close()
                self.source = source
                before = digest(source)
                output = self.root / "case-indirect-output.xlsx"
                plan = self.base_plan(output, [
                    operation("rename_sheet", old_name="Old Sheet", new_name="New Sheet")
                ])
                process, response = run_worker(plan, output)
                self.assertEqual(process.returncode, 0, process.stderr)
                self.assertEqual(response["status"], "unsupported_before_write", response)
                self.assertEqual(response["error"]["kind"], "unsupported_dynamic_sheet_reference")
                self.assertFalse(output.exists())
                self.assertEqual(digest(source), before)

    def test_sheet_rename_rejects_dynamic_indirect_selector_before_output(self):
        source = self.root / "dynamic-rename-source.xlsx"
        book = openpyxl.Workbook()
        old = book.active
        old.title = "Old Sheet"
        old["A1"] = 7
        summary = book.create_sheet("Summary")
        summary["H21"] = "Old Sheet"
        summary["A1"] = '=INDIRECT($H$21&"!A1")'
        book.save(source)
        book.close()
        self.source = source
        source_hash = digest(source)
        output = self.root / "dynamic-rename-output.xlsx"
        plan = self.base_plan(
            output, [operation("rename_sheet", old_name="Old Sheet", new_name="New Sheet")]
        )

        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "unsupported_before_write", response)
        self.assertEqual(
            response["error"]["kind"], "unsupported_dynamic_sheet_reference", response
        )
        self.assertFalse(output.exists())
        self.assertEqual(digest(source), source_hash)

    def test_delete_and_recreate_same_sheet_validates_final_names_and_order(self):
        output = self.root / "recreated-sheet.xlsx"
        plan = self.base_plan(output, [
            operation("delete_sheet", name="DeleteMe"),
            operation("create_sheet_at", name="DeleteMe", index=1),
        ])

        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertEqual(response["operation_count"], 2)
        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved.sheetnames, ["Data", "DeleteMe", "Notes"])
        saved.close()

    def test_insert_rows_is_applied_to_candidate_without_changing_source(self):
        output = self.root / "inserted-rows.xlsx"
        source_hash = digest(self.source)
        plan = self.base_plan(output, [operation("insert_rows", sheet="Data", first_row=2, count=1)])
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertEqual(response["verified_operation_count"], 0)
        self.assertEqual(digest(self.source), source_hash)
        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved["Data"]["A1"].value, "before")
        self.assertIsNone(saved["Data"]["A2"].value)
        self.assertEqual(saved["Data"]["C3"].value, '=A1&"!"')
        self.assertEqual(saved["Data"]["B3"].comment.text, "retain note")
        self.assertEqual(saved["Notes"]["A1"].value, "keep")
        saved.close()

    def test_formula_cache_dependent_on_write_is_left_uncached(self):
        """2026-11-10 用户口径：依赖被写入单元格的公式缓存不再拒绝整个计划。

        计划写入 Data!A1，而 C2 的公式 `=A1&"!"` 依赖 A1。旧行为是写前拒绝；
        新行为是正常写入，但 C2 的旧缓存值（过期）不恢复——输出里该单元格
        没有缓存值，Excel/WPS 打开时按 fullCalcOnLoad/forceFullCalc 重算。
        """
        cached = self.root / "cached.xlsx"
        with zipfile.ZipFile(self.source, "r") as original, zipfile.ZipFile(cached, "w", zipfile.ZIP_DEFLATED) as patched:
            for item in original.infolist():
                data = original.read(item.filename)
                if item.filename == "xl/worksheets/sheet1.xml":
                    root = ET.fromstring(data)
                    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                    cell = root.find(f".//{{{main_ns}}}c[@r='C2']")
                    self.assertIsNotNone(cell)
                    cached_value = cell.find(f"{{{main_ns}}}v")
                    self.assertIsNotNone(cached_value)
                    cached_value.text = "1"
                    ET.register_namespace("", main_ns)
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                patched.writestr(item, data)
        self.assertTrue(zipfile.is_zipfile(cached))
        self.source = cached
        output = self.root / "cached-output.xlsx"
        plan = self.base_plan(output, [operation("set_cell_value", sheet="Data", cell="A1", value={"type": "text", "value": "changed"})])
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertTrue(output.exists())

        # 写入生效。
        saved_formulas = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved_formulas["Data"]["A1"].value, "changed")
        # 公式保留；依赖计划写入的旧缓存值不再恢复（data_only 读不到旧值）。
        self.assertEqual(saved_formulas["Data"]["C2"].value, '=A1&"!"')
        saved_formulas.close()
        saved_values = openpyxl.load_workbook(output, data_only=True)
        self.assertIsNone(saved_values["Data"]["C2"].value)
        saved_values.close()

        # 输出被标记为打开时全量重算。
        with zipfile.ZipFile(str(output), "r") as package:
            workbook_xml = package.read("xl/workbook.xml").decode("utf-8")
        self.assertIn('fullCalcOnLoad="1"', workbook_xml)
        self.assertIn('forceFullCalc="1"', workbook_xml)

    def test_pycode_openpyxl_parity_feature_keeps_formula_cache_and_requests_recalc(self):
        cached = self.root / "pycode-parity-cached.xlsx"
        workbook = openpyxl.load_workbook(self.source)
        workbook["Data"]["C2"] = "=1+1"
        workbook.save(cached)
        workbook.close()
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "2")

        output = self.root / "pycode-parity-output.xlsx"
        plan = self.base_plan(
            output,
            [operation("set_cell_value", sheet="Data", cell="A1", value={"type": "text", "value": "changed"})],
        )
        plan["request_id"] = "pytools-adjust-rural-loan"
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        values = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(values["Data"]["C2"].value, 2)
        values.close()
        formulas = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(formulas["Data"]["C2"].value, "=1+1")
        self.assertTrue(formulas.calculation.fullCalcOnLoad)
        self.assertTrue(formulas.calculation.forceFullCalc)
        formulas.close()

    def test_delete_rows_preserves_unrelated_formula_cache(self):
        cached = self.root / "delete-unrelated-cache.xlsx"
        self.source.replace(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "1")

        output = self.root / "delete-unrelated-cache-output.xlsx"
        plan = self.base_plan(output, [operation(
            "delete_rows", sheet="DeleteMe", first_row=1, count=1
        )])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        saved = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(saved["Data"]["C2"].value, 1)
        self.assertIn("DeleteMe", saved.sheetnames)
        self.assertIsNone(saved["DeleteMe"]["A1"].value)
        saved.close()

    def test_descending_deletions_move_sparse_cells_comments_and_row_dimensions(self):
        worker = load_worker()
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Data"
        sheet["A1"] = "header"
        sheet["A3"] = "delete lower"
        sheet["A7"] = "delete higher"
        sheet["E10"] = "retain"
        sheet["E10"].comment = openpyxl.comments.Comment("note", "tester")
        sheet["E10"].number_format = "0.00"
        sheet.row_dimensions[10].height = 24
        workbook.save(self.source)
        workbook.close()
        output = self.root / "batch-delete.xlsx"
        plan = self.base_plan(output, [
            operation("delete_rows", sheet="Data", first_row=7, count=1),
            operation("delete_rows", sheet="Data", first_row=3, count=1),
        ])
        with patch.object(worker, "_delete_plain_rows", wraps=worker._delete_plain_rows) as batch:
            self.assertEqual(worker._apply(worker_request(plan, output))["status"], "applied")
            batch.assert_called_once()
        result = openpyxl.load_workbook(output)
        try:
            self.assertEqual(result["Data"]["A1"].value, "header")
            self.assertIsNone(result["Data"]["A3"].value)
            self.assertIsNone(result["Data"]["A6"].value)
            self.assertEqual(result["Data"]["E8"].value, "retain")
            self.assertEqual(result["Data"]["E8"].comment.text, "note")
            self.assertEqual(result["Data"]["E8"].number_format, "0.00")
            self.assertEqual(result["Data"].row_dimensions[8].height, 24)
        finally:
            result.close()

    def test_delete_rows_detects_conditional_formatting_before_loading_cells(self):
        from openpyxl.formatting.rule import FormulaRule

        worker = load_worker()
        workbook = openpyxl.load_workbook(self.source)
        workbook["Notes"].conditional_formatting.add("A1:A3", FormulaRule(formula=["A1>0"]))
        workbook.save(self.source)
        workbook.close()
        output = self.root / "blocked-delete.xlsx"
        plan = self.base_plan(output, [operation("delete_rows", sheet="Data", first_row=3, count=1)])
        plan["workbook"]["features_present"] = ["conditional_formatting"]
        with patch.object(openpyxl, "load_workbook") as load:
            with self.assertRaisesRegex(worker.WorkerError, "Notes.*条件格式"):
                worker._apply(worker_request(plan, output))
            load.assert_not_called()
        self.assertFalse(output.exists())

    def test_delete_rows_rewrites_formulas_and_names_in_sequential_coordinates(self):
        from openpyxl.workbook.defined_name import DefinedName

        source = self.root / "delete-with-formulas.xlsx"
        book = openpyxl.load_workbook(self.source)
        sheet = book["DeleteMe"]
        sheet.append(["Header"])
        sheet.append(["same", 10])
        sheet.append(["remove", 20])
        sheet.append(["same", 30])
        sheet["C4"] = "=SUM(B2:B4)+$B$4"
        book["Notes"]["A2"] = "=DeleteMe!$B$4"
        book["Notes"]["A3"] = "=DeleteMe!B3"
        book["Notes"]["A4"] = "=SUM(DeleteMe!B:B)"
        book.defined_names.add(DefinedName("Surviving", attr_text="'DeleteMe'!$B$2:$B$4"))
        sheet.defined_names.add(DefinedName("LocalTotal", attr_text="$B$4"))
        sheet.print_area = "A1:C4"
        sheet.print_title_rows = "1:4"
        book.calculation.fullCalcOnLoad = False
        book.calculation.forceFullCalc = False
        book.save(source)
        book.close()
        self._add_formula_cache(source, "xl/worksheets/sheet2.xml", "A2", "30")
        self._add_formula_cache(source, "xl/worksheets/sheet2.xml", "A4", "60")
        before = digest(source)
        output = self.root / "delete-with-formulas-output.xlsx"
        plan = self.base_plan(output, [
            operation("delete_rows", sheet="DeleteMe", first_row=3, count=1),
            operation("delete_rows", sheet="DeleteMe", first_row=1, count=1),
        ])
        plan["input"] = str(source)
        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertEqual(digest(source), before)
        saved = openpyxl.load_workbook(output)
        self.assertEqual(saved["DeleteMe"]["B2"].value, 30)
        self.assertEqual(saved["DeleteMe"]["C2"].value, "=SUM(B1:B2)+$B$2")
        self.assertEqual(saved["Notes"]["A2"].value, "=DeleteMe!$B$2")
        self.assertEqual(saved["Notes"]["A3"].value, "=DeleteMe!#REF!")
        self.assertEqual(saved["Notes"]["A4"].value, "=SUM(DeleteMe!B:B)")
        self.assertEqual(saved.defined_names["Surviving"].attr_text, "'DeleteMe'!$B$1:$B$2")
        self.assertEqual(saved["DeleteMe"].defined_names["LocalTotal"].attr_text, "$B$2")
        self.assertEqual(saved["DeleteMe"].print_area, "'DeleteMe'!$A$1:$C$2")
        self.assertEqual(saved["DeleteMe"].print_title_rows, "$1:$2")
        self.assertTrue(saved.calculation.fullCalcOnLoad)
        self.assertTrue(saved.calculation.forceFullCalc)
        saved.close()
        values = openpyxl.load_workbook(output, data_only=True)
        self.assertIsNone(values["Notes"]["A2"].value)
        self.assertIsNone(values["Notes"]["A4"].value)
        values.close()

    def test_delete_rows_rejects_dynamic_reference_without_saving(self):
        source = self.root / "delete-dynamic-reference.xlsx"
        book = openpyxl.load_workbook(self.source)
        book["Notes"]["A2"] = '=INDIRECT("DeleteMe!A1")'
        book.save(source)
        book.close()

        before = digest(source)
        output = self.root / "delete-dynamic-reference-output.xlsx"
        plan = self.base_plan(output, [operation(
            "delete_rows", sheet="DeleteMe", first_row=1, count=1
        )])
        plan["input"] = str(source)
        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "unsupported_before_write", response)
        self.assertIn("dynamic", response["error"]["message"])
        self.assertFalse(output.exists())
        self.assertEqual(digest(source), before)

    def test_delete_rows_rejects_a_merge_that_would_be_relocated(self):
        source = self.root / "delete-with-merge.xlsx"
        book = openpyxl.load_workbook(self.source)
        book["DeleteMe"].merge_cells("A3:B3")
        book.save(source)
        book.close()
        before = digest(source)
        output = self.root / "delete-with-merge-output.xlsx"
        plan = self.base_plan(output, [operation(
            "delete_rows", sheet="DeleteMe", first_row=2, count=1
        )])
        plan["input"] = str(source)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "unsupported_before_write", response)
        self.assertEqual(response["error"]["kind"], "unsupported_row_delete_merge")
        self.assertFalse(output.exists())
        self.assertEqual(digest(source), before)

    def test_empty_text_write_keeps_an_explicit_inline_string(self):
        output = self.root / "empty-text-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_value", sheet="Data", cell="B3", value={"type": "text", "value": ""}
        )])
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)

        with zipfile.ZipFile(output, "r") as package:
            root = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
            cell = root.find(
                ".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c[@r='B3']"
            )
            self.assertIsNotNone(cell)
            self.assertEqual(cell.attrib.get("t"), "inlineStr")
            inline = cell.find(
                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is"
            )
            self.assertIsNotNone(inline)
            self.assertIsNotNone(inline.find(
                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
            ))

        saved = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved["Data"]["B3"].value, "")
        saved.close()

    def test_formula_cache_is_preserved_when_write_is_not_a_dependency(self):
        cached = self.root / "cached-unrelated-write.xlsx"
        self.source.replace(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "1")

        output = self.root / "cached-unrelated-write-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_value", sheet="Data", cell="B1", value={"type": "decimal", "value": "7"}
        )])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        saved = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(saved["Data"]["C2"].value, 1)
        saved.close()

    def test_formula_cache_and_dynamic_cell_metadata_survive_unrelated_append(self):
        cached = self.root / "cached-cell-metadata.xlsx"
        self.source.replace(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "1")
        self._add_cell_metadata(cached, "C2")

        output = self.root / "cached-cell-metadata-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_value", sheet="Data", cell="B1", value={"type": "decimal", "value": "8"}
        )])
        plan["input"] = str(cached)
        plan["workbook"]["features_present"] = ["cell_metadata"]
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)

        with zipfile.ZipFile(cached, "r") as source, zipfile.ZipFile(output, "r") as result:
            self.assertEqual(result.read("xl/metadata.xml"), source.read("xl/metadata.xml"))
            relationships = ET.fromstring(result.read("xl/_rels/workbook.xml.rels"))
            self.assertTrue(any(
                element.attrib.get("Type", "").endswith("/sheetMetadata")
                for element in relationships
            ))
            content_types = ET.fromstring(result.read("[Content_Types].xml"))
            self.assertTrue(any(
                element.attrib.get("PartName") == "/xl/metadata.xml"
                for element in content_types
            ))
            workbook_xml = result.read("xl/workbook.xml")
            self.assertIn(b"urn:worker-test:calc-features", workbook_xml)
            worksheet = ET.fromstring(result.read("xl/worksheets/sheet1.xml"))
            cell = worksheet.find(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c[@r='C2']")
            self.assertEqual(cell.attrib.get("cm"), "1")

        saved = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(saved["Data"]["C2"].value, 1)
        saved.close()

    def test_unmodified_column_dimensions_keep_the_original_ooxml_fragment(self):
        source = self.root / "unstyled-columns.xlsx"
        self.source.replace(source)
        self._add_unstyled_column_range(source)
        output = self.root / "unstyled-columns-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_value", sheet="Data", cell="A1", value={"type": "text", "value": "changed"}
        )])
        plan["input"] = str(source)

        def columns(path):
            with zipfile.ZipFile(path, "r") as package:
                xml = package.read("xl/worksheets/sheet1.xml")
            start = xml.index(b"<cols>")
            end = xml.index(b"</cols>", start) + len(b"</cols>")
            return xml[start:end]

        source_columns = columns(source)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        self.assertEqual(columns(output), source_columns)
        self.assertNotIn(b"style=", columns(output))

    @unittest.skipUnless(os.name == "nt", "requires Windows file sharing")
    def test_column_dimension_restore_when_windows_denies_candidate_rename(self):
        import ctypes
        from ctypes import wintypes

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.CreateFileW.argtypes = (
            wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
            wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE,
        )
        kernel.CreateFileW.restype = wintypes.HANDLE
        kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
        kernel.CloseHandle.restype = wintypes.BOOL
        invalid_handle = ctypes.c_void_p(-1).value
        share_read, share_write = 1, 2
        generic_read, open_existing = 0x80000000, 3

        worker = load_worker()
        self._add_unstyled_column_range(self.source)
        input_sha256 = digest(self.source)
        original_replace = os.replace

        for write_allowed in (True, False):
            with self.subTest(write_allowed=write_allowed):
                output = self.root / f"column-candidate-{write_allowed}.xlsx"
                plan = self.base_plan(output, [operation(
                    "set_cell_value", sheet="Data", cell="A3",
                    value={"type": "text", "value": "追加"},
                )])
                handles = []
                rename_errors = []

                def replace_with_reader(source, target):
                    if str(source).endswith(".worksheet-layout.tmp"):
                        handle = kernel.CreateFileW(
                            str(target), generic_read,
                            share_read | (share_write if write_allowed else 0),
                            None, open_existing, 0, None,
                        )
                        self.assertNotEqual(handle, invalid_handle, ctypes.get_last_error())
                        handles.append(handle)
                    try:
                        original_replace(source, target)
                    except OSError as error:
                        rename_errors.append(error.winerror)
                        raise

                try:
                    with patch.object(worker.os, "replace", side_effect=replace_with_reader):
                        if write_allowed:
                            response = worker._apply(worker_request(plan, output))
                            self.assertEqual(response["status"], "applied")
                        else:
                            with self.assertRaises(worker.WorkerError) as failure:
                                worker._apply(worker_request(plan, output))
                            self.assertEqual(failure.exception.kind, "save_failed")
                finally:
                    for handle in handles:
                        kernel.CloseHandle(handle)
                self.assertEqual(len(rename_errors), 1)
                self.assertIn(rename_errors[0], (5, 32))
                self.assertEqual(digest(self.source), input_sha256)
                if write_allowed:
                    with zipfile.ZipFile(self.source) as source, zipfile.ZipFile(output) as saved:
                        sheet = "xl/worksheets/sheet1.xml"
                        self.assertEqual(
                            worker._column_dimension_match(source.read(sheet)).group(0),
                            worker._column_dimension_match(saved.read(sheet)).group(0),
                        )
                    workbook = openpyxl.load_workbook(output)
                    try:
                        self.assertEqual(workbook["Data"]["A3"].value, "追加")
                        self.assertEqual(workbook["Data"]["C2"].value, '=A1&"!"')
                    finally:
                        workbook.close()

    def test_column_and_header_footer_fragments_are_restored_in_one_rewrite(self):
        sheet_part = "xl/worksheets/sheet1.xml"
        self._add_unstyled_column_range(self.source)
        original_fragment = (
            b'<headerFooter alignWithMargins="0" scaleWithDoc="0">'
            b'<oddHeader>&amp;L\n Unit=OldUnit\n</oddHeader>'
            b'<oddFooter xml:space="preserve">&amp;LFooter OldUnit\n\n</oddFooter>'
            b"</headerFooter>"
        )
        with zipfile.ZipFile(self.source, "r") as original:
            source_parts = {
                item.filename: original.read(item.filename)
                for item in original.infolist()
            }
        worksheet_xml = source_parts[sheet_part]
        self.assertIn(b"</worksheet>", worksheet_xml)
        source_parts[sheet_part] = worksheet_xml.replace(
            b"</worksheet>", original_fragment + b"</worksheet>"
        )
        with zipfile.ZipFile(self.source, "w", zipfile.ZIP_DEFLATED) as patched:
            for name, data in source_parts.items():
                patched.writestr(name, data)

        output = self.root / "header-footer.xlsx"
        plan = self.base_plan(
            output,
            [
                operation(
                    "replace_header_text",
                    sheet="Data",
                    search="OldUnit",
                    replacement="NewUnit",
                )
            ],
        )
        worker = load_worker()
        source_hash = digest(self.source)
        with patch.object(
            worker, "_replace_workbook_candidate", wraps=worker._replace_workbook_candidate
        ) as replace_candidate:
            response = worker._apply(worker_request(plan, output))

        self.assertEqual(response["status"], "applied", response)
        layout_replacements = [
            call.args[0].name
            for call in replace_candidate.call_args_list
            if call.args[0].name.endswith(
                (".column-dimensions.tmp", ".header-footers.tmp", ".worksheet-layout.tmp")
            )
        ]
        self.assertEqual(layout_replacements, [output.name + ".worksheet-layout.tmp"])
        self.assertEqual(digest(self.source), source_hash)
        expected_fragment = original_fragment.replace(b"OldUnit", b"NewUnit", 1)
        with zipfile.ZipFile(output, "r") as saved:
            saved_xml = saved.read(sheet_part)
            self.assertEqual(
                worker._column_dimension_match(saved_xml).group(0),
                worker._column_dimension_match(worksheet_xml).group(0),
            )
            self.assertIn(expected_fragment, saved_xml)
            notes_xml = saved.read("xl/worksheets/sheet2.xml")
            self.assertNotIn(b"<headerFooter", notes_xml)

    def test_header_text_replacement_matches_numeric_xml_character_references(self):
        sheet_part = "xl/worksheets/sheet1.xml"
        original_fragment = (
            b'<headerFooter alignWithMargins="0">'
            b'<oddHeader>&amp;L&#21333;&#20301;&#65306;&#19975;&#20803;</oddHeader>'
            b'<oddFooter>&amp;L&#19975;&#20803;</oddFooter>'
            b"</headerFooter>"
        )
        with zipfile.ZipFile(self.source, "r") as original:
            source_parts = {
                item.filename: original.read(item.filename)
                for item in original.infolist()
            }
        worksheet_xml = source_parts[sheet_part]
        source_parts[sheet_part] = worksheet_xml.replace(
            b"</worksheet>", original_fragment + b"</worksheet>"
        )
        with zipfile.ZipFile(self.source, "w", zipfile.ZIP_DEFLATED) as patched:
            for name, data in source_parts.items():
                patched.writestr(name, data)

        output = self.root / "numeric-header-footer.xlsx"
        plan = self.base_plan(
            output,
            [
                operation(
                    "replace_header_text",
                    sheet="Data",
                    search="万元",
                    replacement="万美元",
                )
            ],
        )
        process, response = run_worker(plan, output)

        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        with zipfile.ZipFile(output, "r") as saved:
            root = ET.fromstring(saved.read(sheet_part))
            ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
            header_footer = root.find(ns + "headerFooter")
            self.assertEqual(header_footer.attrib, {"alignWithMargins": "0"})
            self.assertEqual(header_footer.find(ns + "oddHeader").text, "&L单位：万美元")
            self.assertEqual(header_footer.find(ns + "oddFooter").text, "&L万元")

    def test_calculation_chain_is_invalidated_when_cell_value_changes(self):
        source = self.root / "calculation-chain.xlsx"
        self.source.replace(source)
        self._add_formula_cache(source, "xl/worksheets/sheet1.xml", "C2", "1")
        self._add_calculation_chain(source)
        output = self.root / "calculation-chain-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_value", sheet="Data", cell="B1", value={"type": "decimal", "value": "7"}
        )])
        plan["input"] = str(source)

        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        with zipfile.ZipFile(output, "r") as result:
            self.assertNotIn("xl/calcChain.xml", result.namelist())
            relationships = ET.fromstring(result.read("xl/_rels/workbook.xml.rels"))
            self.assertFalse(any(
                element.attrib.get("Type", "").endswith("/calcChain")
                and element.attrib.get("Target") == "calcChain.xml"
                for element in relationships
            ))
            content_types = ET.fromstring(result.read("[Content_Types].xml"))
            self.assertFalse(any(
                element.attrib.get("PartName") == "/xl/calcChain.xml"
                and element.attrib.get("ContentType", "").endswith(".calcChain+xml")
                for element in content_types
            ))
            workbook = ET.fromstring(result.read("xl/workbook.xml"))
            calc_properties = workbook.find(
                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}calcPr"
            )
            self.assertIsNotNone(calc_properties)
            self.assertEqual(calc_properties.attrib.get("fullCalcOnLoad"), "1")
            self.assertEqual(calc_properties.attrib.get("forceFullCalc"), "1")
        cached_values = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(cached_values["Data"]["C2"].value, 1)
        cached_values.close()

    def test_formula_cache_is_preserved_for_style_only_edits(self):
        cached = self.root / "cached-style.xlsx"
        self.source.replace(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "1")

        output = self.root / "cached-style-output.xlsx"
        plan = self.base_plan(output, [operation(
            "set_cell_fill_color", sheet="Data", cell="A1", argb="FFFF0000"
        )])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)

        saved_formulas = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved_formulas["Data"]["C2"].value, '=A1&"!"')
        saved_formulas.close()
        saved_values = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(saved_values["Data"]["C2"].value, 1)
        saved_values.close()

    def test_formula_caches_are_preserved_when_only_appending_a_new_sheet(self):
        cached = self.root / "cached-append.xlsx"
        book = openpyxl.Workbook()
        book.active.title = "Data"
        book["Data"]["A1"] = "=1+1"
        book.save(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "A1", "2")

        output = self.root / "cached-append-output.xlsx"
        plan = self.base_plan(output, [
            operation("create_sheet", name="Added"),
            operation(
                "import_range",
                source_workbook=str(self.import_source), source_sheet="Source",
                source_range="A1:B1", target_sheet="Added", target_start="A1",
                copy_values=True, copy_formulas=False, style_mode="full", copy_comments=False,
                copy_merges=False, copy_row_heights=False, copy_column_widths=False,
                copy_row_hidden=False, copy_column_hidden=False, copy_outline_levels=False,
                copy_all_row_dimensions=False, copy_all_column_dimensions=False,
                materialize_blank_cells=True, hide_zero=False,
            ),
        ])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)

        saved_formulas = openpyxl.load_workbook(output, data_only=False)
        self.assertEqual(saved_formulas["Data"]["A1"].value, "=1+1")
        saved_formulas.close()
        saved_values = openpyxl.load_workbook(output, data_only=True)
        self.assertEqual(saved_values["Data"]["A1"].value, 2)
        saved_values.close()

    def test_formula_cache_inside_materialized_import_range_can_be_replaced(self):
        cached = self.root / "cached-target.xlsx"
        openpyxl.Workbook().save(cached)
        workbook = openpyxl.load_workbook(cached)
        workbook.active.title = "Data"
        workbook["Data"]["C2"] = "=1+1"
        workbook.save(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "2")

        output = self.root / "cached-target-output.xlsx"
        plan = self.base_plan(output, [operation(
            "import_range",
            source_workbook=str(self.import_source), source_sheet="Source",
            source_range="A1:C2", target_sheet="Data", target_start="A1",
            copy_values=True, copy_formulas=True, style_mode="full", copy_comments=True,
            copy_merges=True, copy_row_heights=False, copy_column_widths=False,
            copy_row_hidden=False, copy_column_hidden=False, copy_outline_levels=False,
            copy_all_row_dimensions=False, copy_all_column_dimensions=False,
            materialize_blank_cells=True, hide_zero=False,
        )])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "applied", response)
        saved_values = openpyxl.load_workbook(output, data_only=True)
        self.assertIsNone(saved_values["Data"]["C2"].value)
        saved_values.close()
        saved_formulas = openpyxl.load_workbook(output, data_only=False)
        self.assertIsNone(saved_formulas["Data"]["C2"].value)
        saved_formulas.close()

    def test_materialized_import_range_does_not_cover_formula_cache_outside_target(self):
        cached = self.root / "cached-target-outside.xlsx"
        openpyxl.Workbook().save(cached)
        workbook = openpyxl.load_workbook(cached)
        workbook.active.title = "Data"
        workbook["Data"]["C2"] = "=1+1"
        workbook.save(cached)
        self._add_formula_cache(cached, "xl/worksheets/sheet1.xml", "C2", "2")

        output = self.root / "cached-target-outside-output.xlsx"
        plan = self.base_plan(output, [operation(
            "import_range",
            source_workbook=str(self.import_source), source_sheet="Source",
            source_range="A1:B2", target_sheet="Data", target_start="A1",
            copy_values=True, copy_formulas=True, style_mode="full", copy_comments=True,
            copy_merges=True, copy_row_heights=False, copy_column_widths=False,
            copy_row_hidden=False, copy_column_hidden=False, copy_outline_levels=False,
            copy_all_row_dimensions=False, copy_all_column_dimensions=False,
            materialize_blank_cells=True, hide_zero=False,
        )])
        plan["input"] = str(cached)
        process, response = run_worker(plan, output)
        self.assertEqual(process.returncode, 0, process.stderr)
        self.assertEqual(response["status"], "unsupported_before_write")
        self.assertEqual(response["error"]["kind"], "formula_cache_not_preserved")
        self.assertFalse(output.exists())

    def test_operation_error_is_structured_and_does_not_publish_output(self):
        output = self.root / "failed.xlsx"
        plan = self.base_plan(output, [operation("set_cell_value", sheet="Missing", cell="A1", value={"type": "text", "value": "x"})])
        process, response = run_worker(plan, output)
        self.assertNotEqual(process.returncode, 0)
        self.assertEqual(response["status"], "failed")
        self.assertEqual(response["error"]["kind"], "operation_failed")
        self.assertFalse(output.exists())

    def test_append_saves_literal_empty_text_without_package_repair(self):
        from openpyxl.cell.rich_text import CellRichText

        worker = load_worker()
        workbook = openpyxl.load_workbook(self.source)
        workbook["Data"]["A4"] = CellRichText([""])
        workbook["Data"]["B4"] = CellRichText([""])
        workbook["Data"]["C4"] = '=""'
        workbook["Notes"]["B1"] = CellRichText([""])
        workbook["Data"].column_dimensions["B"].width = 24
        workbook["Data"].oddHeader.center.text = "Append report"
        workbook.save(self.source)
        workbook.close()
        source_sha = digest(self.source)
        output = self.root / "append-empty-text.xlsx"
        plan = self.base_plan(output, [
            operation("set_cell_value", sheet="Data", cell="B4",
                      value={"type": "blank"}),
            operation("set_cell_value", sheet="Data", cell="A5",
                      value={"type": "text", "value": ""}),
            operation("set_cell_value", sheet="Data", cell="B5",
                      value={"type": "text", "value": " added "}),
        ])
        request = worker_request(plan, output)
        request["preserve_formula_caches"] = False
        request["normalize_default_cell_styles"] = False
        with (patch.object(worker, "_restore_unmodified_empty_strings") as restore_existing,
              patch.object(worker, "_restore_planned_empty_strings") as restore_new,
              patch.object(worker, "_preserve_significant_string_whitespace") as separate_whitespace):
            self.assertEqual(worker._apply(request)["status"], "applied")
            restore_existing.assert_not_called()
            restore_new.assert_not_called()
            separate_whitespace.assert_not_called()
        self.assertEqual(worker._explicit_empty_strings(output), {
            ("Data", "A4"), ("Data", "A5"), ("Notes", "B1"),
        })
        for address in ("B4", "C4"):
            with self.subTest(address=address), self.assertLogs(level="WARNING"):
                valid, issue = worker._validate_saved_workbook(output, ["Data"], {("Data", address)})
                self.assertFalse(valid)
                self.assertIn(f"Data!{address}", issue)
        with output.open("rb") as saved:
            workbook = openpyxl.load_workbook(saved)
            self.assertIsNone(workbook["Data"]["B4"].value)
            self.assertEqual(workbook["Data"]["C4"].value, '=""')
            self.assertEqual(workbook["Data"]["B5"].value, " added ")
            self.assertEqual(workbook["Data"].column_dimensions["B"].width, 24)
            self.assertEqual(workbook["Data"].oddHeader.center.text, "Append report")
            workbook.close()
        self.assertEqual(digest(self.source), source_sha)

    def test_append_does_not_scan_existing_formula_caches_or_force_recalculation(self):
        worker = load_worker()
        workbook = openpyxl.load_workbook(self.source)
        workbook.calculation.fullCalcOnLoad = False
        workbook.calculation.forceFullCalc = False
        workbook.save(self.source)
        workbook.close()
        self._add_formula_cache(self.source, "xl/worksheets/sheet1.xml", "C2", "5")
        source_sha = digest(self.source)

        output = self.root / "append-no-cache-work.xlsx"
        plan = self.base_plan(output, [operation(
            "import_range",
            source_workbook=str(self.import_source), source_sheet="Source",
            source_range="A1:C1", target_sheet="Notes", target_start="A2",
            copy_values=True, copy_formulas=True, style_mode="full",
        )])
        request = worker_request(plan, output)
        request["preserve_formula_caches"] = False
        with (patch.object(worker, "_formula_cache_write_conflict") as preflight_cache,
              patch.object(worker, "_formula_cache_values") as load_caches,
              patch.object(worker, "_preserve_formula_caches") as restore_caches):
            self.assertEqual(worker._apply(request)["status"], "applied")
            preflight_cache.assert_not_called()
            load_caches.assert_not_called()
            restore_caches.assert_not_called()

        result = openpyxl.load_workbook(output)
        try:
            self.assertEqual(result["Notes"]["A1"].value, "keep")
            self.assertEqual(result["Notes"]["A2"].value, "imported")
            self.assertEqual(result["Notes"]["C2"].value, "=1+1")
            self.assertEqual(result["Data"]["C2"].value, '=A1&"!"')
            self.assertFalse(result.calculation.fullCalcOnLoad)
            self.assertFalse(result.calculation.forceFullCalc)
        finally:
            result.close()
        self.assertEqual(digest(self.source), source_sha)

    def test_error_diagnostics_preserve_outer_and_deep_stack_frames(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("worker_full_trace_test", WORKER)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        errors = [
            (RuntimeError("synthetic internal failure"), 1, "failed"),
            (module.WorkerError("operation_failed", "synthetic operation failure"), 1, "failed"),
            (module.WorkerError("unsupported_input", "synthetic rejection", unsupported=True), 0, "unsupported_before_write"),
        ]
        for index, (error, exit_code, status) in enumerate(errors):
            with self.subTest(status=status, kind=type(error).__name__):
                namespace = {"diagnostic_error": error}
                functions = ["def diagnostic_level_0(request): return diagnostic_level_1()"]
                functions += [
                    f"def diagnostic_level_{depth}(): return diagnostic_level_{depth + 1}()"
                    for depth in range(1, 20)
                ]
                functions.append("def diagnostic_level_20(): raise diagnostic_error")
                exec("\n".join(functions), namespace)
                module._apply = namespace["diagnostic_level_0"]
                request = self.root / f"trace-{index}.request.json"
                response = self.root / f"trace-{index}.response.json"
                request.write_text('{"request_id": "trace-check"}', encoding="utf-8")
                self.assertEqual(module._run(request, response), exit_code)
                result = json.loads(response.read_text(encoding="utf-8"))
                self.assertEqual(result["status"], status)
                self.assertEqual(result["request_id"], "trace-check")
                evidence_dir = os.environ.get("RUSTTOOLS_LOGGING_EVIDENCE_DIR")
                if evidence_dir:
                    evidence = Path(evidence_dir) / "worker-trace"
                    evidence.mkdir(parents=True, exist_ok=True)
                    (evidence / f"response-{index}.json").write_text(
                        json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8"
                    )
                trace = result["diagnostics"]["traceback"]
                self.assertIn("diagnostic_level_0", trace)
                self.assertIn("diagnostic_level_20", trace)



    def test_saved_output_allows_content_differences_and_extra_sheets(self):
        worker = load_worker()
        output = self.root / "drift.xlsx"
        plan = self.base_plan(output, [
            operation("set_cell_value", sheet="Data", cell="A1",
                      value={"type": "text", "value": "expected"})
        ])
        request = output.with_suffix(".request.json")
        response = output.with_suffix(".response.json")
        request.write_text(json.dumps(worker_request(plan, output)), encoding="utf-8")

        def modify_candidate(candidate, _operations):
            saved = openpyxl.load_workbook(candidate)
            saved["Data"]["A1"] = "different"
            saved["Data"]["A1"].font = Font(bold=True)
            saved["Data"]["C2"] = "=42"
            saved.create_sheet("Extra", 0)
            saved.save(candidate)
            saved.close()

        with patch.object(worker, "_restore_planned_empty_strings", modify_candidate):
            code = worker._run(request, response)
        self.assertEqual(code, 0, response.read_text(encoding="utf-8"))
        self.assertEqual(json.loads(response.read_text(encoding="utf-8"))["status"], "applied")
        # The fixture deliberately has an uncached formula.
        saved = openpyxl.load_workbook(output, data_only=True)
        self.assertIsNone(saved["Data"]["C2"].value)
        saved.close()

    def test_append_formula_cache_batch_preserves_types_and_leaves_ambiguous_cells(self):
        worker = load_worker()
        sheet = (
            b'<worksheet><sheetData><row r="1">'
            b'<c r="A1" s="1"/><c r="B1"><f>2+3</f><v/></c>'
            b'<c r="C1"><f>text</f></c><c r="D1"><f>1</f><v/></c>'
            b'<c r="D1"><f>2</f><v/></c><c r="E1"><v>42</v></c>'
            b'</row></sheetData></worksheet>'
        )
        with self.assertLogs(worker.__name__, level="WARNING") as warnings:
            result = worker._restore_formula_cache_cells(sheet, {
                "A1": (None, "1"),
                "B1": (None, "5"),
                "C1": ("str", "A&B<"),
                "D1": (None, "6"),
                "E1": (None, "7"),
            })
        root = ET.fromstring(result)
        self.assertEqual(root.find(".//c[@r='A1']").attrib, {"r": "A1", "s": "1"})
        self.assertEqual(root.findtext(".//c[@r='B1']/v"), "5")
        self.assertEqual(root.find(".//c[@r='C1']").get("t"), "str")
        self.assertEqual(root.findtext(".//c[@r='C1']/v"), "A&B<")
        self.assertTrue(all(not node.findtext("v") for node in root.findall(".//c[@r='D1']")))
        self.assertEqual(root.findtext(".//c[@r='E1']/v"), "42")
        self.assertTrue(any("D1" in message for message in warnings.output))

    def test_soft_append_omits_default_style_rewrite_and_keeps_formulas(self):
        worker = load_worker()
        output = self.root / "soft-append.xlsx"
        self._add_formula_cache(self.source, "xl/worksheets/sheet1.xml", "C2", "5")
        request = worker_request(self.base_plan(output, [
            operation("set_cell_value", sheet="Notes", cell="A2",
                      value={"type": "text", "value": "appended"}),
        ]), output)
        request["normalize_default_cell_styles"] = False
        source_sha = digest(self.source)
        with patch.object(worker, "_materialize_explicit_style_attributes") as normalize:
            self.assertEqual(worker._apply(request)["status"], "applied")
            normalize.assert_not_called()
        with zipfile.ZipFile(output) as archive:
            self.assertIn(b"<v>5</v>", archive.read("xl/worksheets/sheet1.xml"))
        result = openpyxl.load_workbook(output)
        try:
            self.assertEqual(result["Data"]["C2"].value, '=A1&"!"')
            self.assertEqual(result["Notes"]["A2"].value, "appended")
        finally:
            result.close()
        self.assertEqual(digest(self.source), source_sha)

    def test_failed_saved_output_validation_keeps_candidate_and_input(self):
        worker = load_worker()
        source_hash = digest(self.source)
        for kind in ("missing_sheet", "unreadable", "missing_sheet_roster_off"):
            with self.subTest(kind=kind):
                output = self.root / (kind + ".xlsx")
                plan = self.base_plan(output, [
                    operation("set_cell_value", sheet="Data", cell="A1",
                              value={"type": "decimal", "value": "5"})
                ])
                request = output.with_suffix(".request.json")
                response = output.with_suffix(".response.json")
                should_fail = kind != "missing_sheet_roster_off"
                payload = worker_request(plan, output)
                payload.update(verify_content=False, verify_sheet_names=kind == "missing_sheet")
                request.write_text(json.dumps(payload), encoding="utf-8")
                candidate_hash = None

                def break_candidate(candidate, _operations):
                    nonlocal candidate_hash
                    if kind == "unreadable":
                        candidate.write_bytes(b"damaged saved workbook")
                    else:
                        saved = openpyxl.load_workbook(candidate)
                        saved.remove(saved["Notes"])
                        saved.save(candidate)
                        saved.close()
                    candidate_hash = digest(candidate)

                with patch.object(worker, "_restore_planned_empty_strings", break_candidate):
                    if should_fail:
                        with self.assertLogs(worker.__name__, level="WARNING") as messages:
                            self.assertEqual(worker._run(request, response), 1)
                        self.assertIn(str(output), messages.output[0])
                    else:
                        self.assertEqual(worker._run(request, response), 0)
                result = json.loads(response.read_text(encoding="utf-8"))
                self.assertEqual(result["status"], "validation_failed" if should_fail else "applied")
                if should_fail:
                    self.assertEqual(result["error"]["kind"], "saved_output_validation_failed")
                self.assertEqual(digest(output), candidate_hash)
                self.assertEqual(digest(self.source), source_hash)


class SavedWorkbookStructureTest(unittest.TestCase):

    def setUp(self):
        self.validate = load_worker()._validate_saved_workbook
        self.root = Path(tempfile.mkdtemp(prefix="worker-style-integrity-"))
        self.addCleanup(self._cleanup)

    def _cleanup(self):
        import shutil
        shutil.rmtree(self.root, ignore_errors=True)

    def _workbook_with_styles(self, path, cellxfs_body, declared_count, sheet_xml):
        styles = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{declared_count}">{cellxfs_body}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>'
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')
            archive.writestr("_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
            archive.writestr("xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>')
            archive.writestr("xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
            archive.writestr("xl/styles.xml", styles)
            archive.writestr("xl/worksheets/sheet1.xml", sheet_xml)

    def test_out_of_range_style_reference_is_rejected(self):
        target = self.root / "oob.xlsx"
        self._workbook_with_styles(
            target,
            cellxfs_body='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
            declared_count=1,
            sheet_xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                      '<sheetData><row r="1"><c r="A1" t="inlineStr" s="5"><is><t>x</t></is></c></row></sheetData></worksheet>',
        )
        valid, _ = self.validate(target, ["Data"])
        self.assertFalse(valid)
        valid, issue = self.validate(target, ["Data"], set())
        self.assertFalse(valid)
        self.assertIn("Data!A1", issue)

    def test_out_of_range_column_dimension_style_is_rejected(self):
        target = self.root / "column-style-oob.xlsx"
        self._workbook_with_styles(
            target,
            cellxfs_body='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
            declared_count=1,
            sheet_xml=(
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<x:cols><x:col min="1" max="1" style="1"/></x:cols>'
                '<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>x</x:t>'
                '</x:is></x:c></x:row></x:sheetData></x:worksheet>'
            ),
        )
        valid, _ = self.validate(target, ["Data"])
        self.assertFalse(valid)
        valid, issue = self.validate(target, ["Data"], set())
        self.assertFalse(valid)
        self.assertIn("Data!1", issue)

    def test_append_readback_checks_sheet_xml_after_the_last_expected_cell(self):
        target = self.root / "truncated.xlsx"
        self._workbook_with_styles(
            target,
            cellxfs_body='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
            declared_count=1,
            sheet_xml=(
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<dimension ref="A1"/><sheetData><row r="1"><c r="A1" t="inlineStr">'
                '<is><t/></is></c></row></sheetData>'
            ),
        )
        valid, issue = self.validate(target, ["Data"], {("Data", "A1")})
        self.assertFalse(valid)
        self.assertIn("ParseError", issue)

    def test_count_mismatch_passes_when_openpyxl_can_load(self):
        target = self.root / "mismatch.xlsx"
        self._workbook_with_styles(
            target,
            cellxfs_body='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
            declared_count=9,
            sheet_xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                      '<sheetData><row r="1"><c r="A1" t="inlineStr" s="0"><is><t>x</t></is></c></row></sheetData></worksheet>',
        )
        self.assertEqual(self.validate(target, ["Data"]), (True, None))

    def test_consistent_table_passes(self):
        target = self.root / "consistent.xlsx"
        self._workbook_with_styles(
            target,
            cellxfs_body='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                         '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center"/></xf>',
            declared_count=2,
            sheet_xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                      '<sheetData><row r="1"><c r="A1" t="inlineStr" s="1"><is><t>x</t></is></c></row></sheetData></worksheet>',
        )
        self.assertEqual(self.validate(target, ["Data"]), (True, None))


if __name__ == "__main__":
    unittest.main()
