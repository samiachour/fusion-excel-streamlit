import io
import json
import unittest

import pandas as pd

from excel_merge import (
    configuration_json,
    csv_bytes,
    make_configuration,
    merge_workbooks,
    parse_configuration,
    qualify_column,
    select_and_rename,
    suggested_export_names,
)


class ExcelMergeTests(unittest.TestCase):
    def test_merge_and_select_renamed_columns(self):
        frames = {
            "clients.xlsx": pd.DataFrame({"ID": [1, 2], "Nom": ["A", "B"]}),
            "commandes.xlsx": pd.DataFrame({"ID": [1, 1, 3], "Montant": [10, 20, 30]}),
        }
        merged = merge_workbooks(
            frames,
            "clients.xlsx",
            [
                {
                    "file": "commandes.xlsx",
                    "left_on": qualify_column("clients.xlsx", "ID"),
                    "right_on": qualify_column("commandes.xlsx", "ID"),
                    "how": "left",
                }
            ],
        )

        result = select_and_rename(
            merged,
            [
                (qualify_column("clients.xlsx", "Nom"), "Nom du client"),
                (qualify_column("commandes.xlsx", "Montant"), "Total"),
            ],
        )

        self.assertEqual(list(result.columns), ["Nom du client", "Total"])
        self.assertEqual(len(result), 3)
        self.assertEqual(result["Nom du client"].tolist(), ["A", "A", "B"])

    def test_merge_rejects_missing_join_column(self):
        frames = {
            "a.xlsx": pd.DataFrame({"id": [1]}),
            "b.xlsx": pd.DataFrame({"id": [1]}),
        }

        with self.assertRaisesRegex(ValueError, "introuvable"):
            merge_workbooks(
                frames,
                "a.xlsx",
                [{"file": "b.xlsx", "left_on": "missing", "right_on": "b.xlsx :: id", "how": "left"}],
            )

    def test_inner_and_outer_joins_have_expected_rows(self):
        frames = {
            "a.xlsx": pd.DataFrame({"id": [1, 2]}),
            "b.xlsx": pd.DataFrame({"code": [2, 3]}),
        }
        join = {
            "file": "b.xlsx",
            "left_on": qualify_column("a.xlsx", "id"),
            "right_on": qualify_column("b.xlsx", "code"),
        }

        inner = merge_workbooks(frames, "a.xlsx", [{**join, "how": "inner"}])
        outer = merge_workbooks(frames, "a.xlsx", [{**join, "how": "outer"}])

        self.assertEqual(len(inner), 1)
        self.assertEqual(len(outer), 3)

    def test_successive_joins_can_use_columns_from_previous_files(self):
        frames = {
            "fichier1.xlsx": pd.DataFrame(
                {"ID": [1, 2], "Nom": ["Alice", "Bob"]}
            ),
            "fichier2.xlsx": pd.DataFrame(
                {"ID client": [1, 2], "Code service": ["S1", "S2"]}
            ),
            "fichier3.xlsx": pd.DataFrame(
                {"Service": ["S1", "S2"], "Libellé": ["Ventes", "RH"]}
            ),
        }

        result = merge_workbooks(
            frames,
            "fichier1.xlsx",
            [
                {
                    "file": "fichier2.xlsx",
                    "left_on": qualify_column("fichier1.xlsx", "ID"),
                    "right_on": qualify_column("fichier2.xlsx", "ID client"),
                    "how": "inner",
                },
                {
                    "file": "fichier3.xlsx",
                    "left_on": qualify_column("fichier2.xlsx", "Code service"),
                    "right_on": qualify_column("fichier3.xlsx", "Service"),
                    "how": "inner",
                },
            ],
        )

        self.assertEqual(result["fichier3.xlsx :: Libellé"].tolist(), ["Ventes", "RH"])

    def test_configuration_round_trip(self):
        configuration = make_configuration(
            base_file="clients.xlsx",
            sheets={"clients.xlsx": "Feuil1", "commandes.xlsx": "Données"},
            joins=[
                {
                    "file": "commandes.xlsx",
                    "left_on": "clients.xlsx :: ID",
                    "right_on": "commandes.xlsx :: ID",
                    "how": "inner",
                }
            ],
            selected_columns=[("clients.xlsx :: Nom", "Nom complet")],
        )

        loaded = parse_configuration(configuration_json(configuration))

        self.assertEqual(loaded, configuration)
        self.assertEqual(json.loads(configuration_json(configuration)), configuration)

    def test_configuration_rejects_unknown_version(self):
        with self.assertRaisesRegex(ValueError, "Version"):
            parse_configuration(b'{"version": 99}')

    def test_legacy_configuration_is_migrated(self):
        legacy = {
            "version": 1,
            "base_file": "clients.xlsx",
            "sheets": {"clients.xlsx": "Feuil1", "commandes.xlsx": "Feuil1"},
            "joins": [
                {
                    "file": "commandes.xlsx",
                    "left_on": "clients.xlsx :: ID",
                    "right_on": "commandes.xlsx :: Numero client",
                    "how": "left",
                }
            ],
            "columns": [{"source": "clients.xlsx :: Nom", "name": "Nom complet"}],
        }

        loaded = parse_configuration(json.dumps(legacy).encode("utf-8"))

        self.assertEqual(
            loaded["joins"],
            [
                {
                    "file": "commandes.xlsx",
                    "left_on": "clients.xlsx :: ID",
                    "right_on": "commandes.xlsx :: Numero client",
                    "how": "inner",
                }
            ],
        )
        self.assertTrue(loaded["migration_warning"])

    def test_version_two_configuration_is_migrated(self):
        previous = {
            "version": 2,
            "base_file": "clients.xlsx",
            "sheets": {
                "clients.xlsx": "Feuil1",
                "commandes.xlsx": "Feuil1",
                "details.xlsx": "Feuil1",
            },
            "keys": {
                "clients.xlsx": "clients.xlsx :: ID",
                "commandes.xlsx": "commandes.xlsx :: ID client",
                "details.xlsx": "details.xlsx :: Code service",
            },
            "join_type": "outer",
            "columns": [{"source": "clients.xlsx :: Nom", "name": "Nom"}],
        }

        loaded = parse_configuration(json.dumps(previous).encode("utf-8"))

        self.assertEqual(
            [(join["file"], join["left_on"], join["right_on"], join["how"]) for join in loaded["joins"]],
            [
                ("commandes.xlsx", "clients.xlsx :: ID", "commandes.xlsx :: ID client", "outer"),
                ("details.xlsx", "clients.xlsx :: ID", "details.xlsx :: Code service", "outer"),
            ],
        )

    def test_export_rejects_duplicate_renamed_headers(self):
        frame = pd.DataFrame({"a": [1], "b": [2]})

        with self.assertRaisesRegex(ValueError, "uniques"):
            select_and_rename(frame, [("a", "Valeur"), ("b", "valeur")])

    def test_suggested_export_names_disambiguate_repeated_headers(self):
        names = suggested_export_names(
            ["clients.xlsx :: ID", "orders.xlsx :: ID", "clients.xlsx :: Name"]
        )

        self.assertEqual(
            names,
            ["ID (clients.xlsx)", "ID (orders.xlsx)", "Name"],
        )
        self.assertEqual(len({name.casefold() for name in names}), len(names))

    def test_exported_csv_can_be_read_back(self):
        source = pd.DataFrame({"Nom": ["A"], "Total": [12.5]})

        content = csv_bytes(source)

        result = pd.read_csv(io.BytesIO(content))
        pd.testing.assert_frame_equal(result, source)


if __name__ == "__main__":
    unittest.main()
