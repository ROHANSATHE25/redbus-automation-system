import unittest
import sys
import os

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from classifier import (
    classify_bus_model,
    categorize_summary_row,
    get_base_operator_name,
    partition_buses_for_route_block,
)


class TestClassifier(unittest.TestCase):

    def test_volvo_classification(self):
        cases = [
            ("Volvo 9600", "A/C Sleeper (2+1)"),
            ("Volvo B11R", "Multi Axle Semi-Sleeper"),
            ("Volvo", "Volvo A/C"),
            ("Volvo 9400", "Intercity Volvo"),
        ]
        for model, b_type in cases:
            res = classify_bus_model(model, b_type)
            self.assertEqual(res["category"], "VOLVO", f"Failed for {model}")
            self.assertTrue(res["is_volvo"])
            self.assertFalse(res["is_tata_benz"])
            self.assertFalse(res["is_normal"])

    def test_benz_and_tata_classification(self):
        cases = [
            ("Bharat Benz", "A/C Sleeper (2+1)"),
            ("BharatBenz", "AC Sleeper"),
            ("Mercedes-Benz", "Multi Axle AC"),
            ("Mercedes", "Mercedes Benz A/C"),
            ("MercedesBenZ", "Sleeper"),
            ("Tata", "Tata Ultra AC"),
        ]
        for model, b_type in cases:
            res = classify_bus_model(model, b_type)
            self.assertEqual(res["category"], "TATA/BENZ", f"Failed for {model}")
            self.assertTrue(res["is_tata_benz"])
            self.assertFalse(res["is_volvo"])
            self.assertFalse(res["is_normal"])

    def test_normal_and_other_makes_not_benz(self):
        cases = [
            ("Scania", "Scania Multi Axle"),
            ("Ashok Leyland", "Non-AC Seater"),
            ("Eicher", "Mini Bus"),
            ("Standard", "Express Sleeper"),
        ]
        for model, b_type in cases:
            res = classify_bus_model(model, b_type)
            self.assertEqual(res["category"], "NORMAL", f"Failed for {model}")
            self.assertFalse(res["is_volvo"])
            self.assertFalse(res["is_tata_benz"], f"Must not classify {model} as Benz!")
            self.assertTrue(res["is_normal"])

    def test_unverified_model_handling(self):
        res = classify_bus_model(None, "A/C Seater")
        self.assertTrue(res["is_unverified"])
        self.assertFalse(res["is_volvo"])
        self.assertFalse(res["is_tata_benz"])
        self.assertEqual(res["category"], "NORMAL")

    def test_mutual_exclusivity_partitioning(self):
        # Define summary rows for a route block
        summary_rows = [
            (3, "VRL TRAVELS "),
            (4, "VRL TRAVELS (VOLVO)"),
            (5, "VRL TRAVELS (TATA/ BENZ)"),
            (6, "PURPLE (NORMAL)"),
            (7, "PURPLE (VOLVO)"),
            (8, "PURPLE (TATA/ BENZ)"),
            (9, "OTHER"),
        ]

        buses = [
            # VRL buses
            {"Operator": "VRL Travels", "Model Type": "Volvo 9600", "busType": "AC Sleeper"},
            {"Operator": "VRL Travels", "Model Type": "Bharat Benz", "busType": "AC Sleeper"},
            {"Operator": "VRL Travels", "Model Type": "Scania", "busType": "AC Sleeper"},
            # PURPLE buses
            {"Operator": "Prasanna Purple", "Model Type": "Volvo B11R", "busType": "AC Sleeper"},
            {"Operator": "Purple Travels", "Model Type": "Mercedes-Benz", "busType": "AC Sleeper"},
            {"Operator": "Purple Grand", "Model Type": "Ashok Leyland", "busType": "Non-AC"},
            # OTHER buses
            {"Operator": "SRS Travels", "Model Type": "Volvo 9600", "busType": "AC"},
            {"Operator": "Konduskar", "Model Type": "Tata", "busType": "AC"},
        ]

        counts = partition_buses_for_route_block(buses, summary_rows)

        # Total buses = 8
        self.assertEqual(sum(counts.values()), 8)

        # VRL breakdown: 1 Volvo, 1 Benz, 1 Normal
        self.assertEqual(counts[3], 1, "VRL Normal should be 1")
        self.assertEqual(counts[4], 1, "VRL Volvo should be 1")
        self.assertEqual(counts[5], 1, "VRL Benz should be 1")

        # PURPLE breakdown: 1 Volvo, 1 Benz, 1 Normal
        self.assertEqual(counts[6], 1, "Purple Normal should be 1")
        self.assertEqual(counts[7], 1, "Purple Volvo should be 1")
        self.assertEqual(counts[8], 1, "Purple Benz should be 1")

        # OTHER breakdown: SRS + Konduskar = 2
        self.assertEqual(counts[9], 2, "Other row should be 2")


if __name__ == "__main__":
    unittest.main()
