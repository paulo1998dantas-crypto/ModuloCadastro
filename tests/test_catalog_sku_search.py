import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import supabase_store as store


class CatalogSkuSearchTests(unittest.TestCase):
    def test_numeric_registration_search_keeps_all_existing_filters(self):
        row = {"id": 2891, "sku": "30200355", "search_text": "CJ BANCOS REC BJD", "ativo": True}

        def request(method, table, params):
            self.assertEqual((method, table), ("GET", store.REGISTRATIONS_TABLE))
            self.assertIn(("or", "(sku.eq.30200355,search_text.ilike.*30200355*)"), params)
            self.assertIn(("category_key", "eq.bancos"), params)
            self.assertIn(("ativo", "is.true"), params)
            self.assertIn(("sku", "like.30%"), params)
            self.assertIn(("field_values->>cj_layout", "ilike.*4,3,3,3,3*"), params)
            self.assertNotIn("search_text", dict(params))
            return [dict(row)]

        with (
            patch.object(store, "_request", side_effect=request),
            patch.object(store, "_group_label_map", return_value={}),
        ):
            results = store.list_registrations(
                "bancos", query=" 30200355 ", filters={"cj_layout": "4,3,3,3,3"}, group_code="30"
            )

        self.assertEqual([item["sku"] for item in results], ["30200355"])

    def test_description_search_is_unchanged(self):
        with (
            patch.object(store, "_request", return_value=[]) as request,
            patch.object(store, "_group_label_map", return_value={}),
        ):
            store.list_registrations("bancos", query="  Bancos fixos  ", include_inactive=True)

        params = dict(request.call_args.args[2])
        self.assertEqual(params.get("search_text"), "ilike.*BANCOS FIXOS*")
        self.assertNotIn("ativo", params)
        self.assertNotIn("or", params)

    def test_bom_parent_code_preserves_component_and_category_filters(self):
        header = {"id": 757, "parent_sku": "30200331", "search_text": "CJ BANCOS FIXOS"}
        component = {"id": 1, "bom_id": 757, "component_sku": "10200001", "quantidade": 1}

        def request_all_in(table, params, column, values):
            self.assertEqual((column, values), ("id" if table == store.BOM_HEADERS_TABLE else "bom_id", ["757"]))
            if table == store.BOM_HEADERS_TABLE:
                self.assertIn(("parent_category_key", "eq.bancos"), params)
                self.assertIn(("or", "(parent_sku.eq.30200331,search_text.ilike.*30200331*)"), params)
                return [dict(header)]
            self.assertIn(("search_text", "ilike.*10200001*"), params)
            return [dict(component)]

        with (
            patch.object(store, "_request_all", return_value=[{"bom_id": 757}]) as component_lookup,
            patch.object(store, "_request_all_in", side_effect=request_all_in),
            patch.object(store, "_catalog_data_by_sku", return_value={
                "30200331": {"ativo": False},
                "10200001": {"ativo": True},
            }),
        ):
            self.assertEqual(store.list_boms(
                category_key="bancos", parent_query="30200331", component_query="10200001"
            ), [])
            rows = store.list_boms(
                category_key="bancos", parent_query="30200331",
                component_query="10200001", include_inactive=True,
            )
            self.assertIn(("search_text", "ilike.*10200001*"), component_lookup.call_args.args[1])

        self.assertEqual([row["parent_sku"] for row in rows], ["30200331"])
        self.assertEqual(rows[0]["parent_status"], "INATIVO")

    def test_filtered_registration_export_uses_the_same_code_search(self):
        def request(method, table, params):
            self.assertIn(("or", "(sku.eq.30200355,search_text.ilike.*30200355*)"), params)
            return [{
                "id": 2891, "sku": "30200355", "search_text": "CJ BANCOS REC BJD", "ativo": True,
            }]

        with (
            tempfile.TemporaryDirectory() as folder,
            patch.object(store, "EXPORT_DIR", Path(folder)),
            patch.object(store, "_request", side_effect=request),
            patch.object(store, "_group_label_map", return_value={}),
        ):
            path = store.export_registrations("bancos", query="30200355")
            workbook = load_workbook(path, data_only=True)
            try:
                rows = list(workbook.active.values)
            finally:
                workbook.close()

        self.assertEqual(rows[1][rows[0].index("SKU")], "30200355")


if __name__ == "__main__":
    unittest.main()
