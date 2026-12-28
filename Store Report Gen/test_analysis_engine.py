import unittest

from analysis_engine import Table, build_summary_tables


class SummaryUomTests(unittest.TestCase):
    def test_summary_splits_by_uom_and_keeps_issue_qty_numeric(self):
        table = Table(
            section="Fabric",
            sub="Order Item",
            header=["SL", "UOM", "Issue Return Qty", "Receive Return Qty"],
            header_row=1,
            rows=[
                [1, "Pcs", 2, 3],
                [2, "Kg", 4, 0],
                [3, "Pcs", -1, 0],
            ],
        )

        summary, _, _ = build_summary_tables([table])

        self.assertEqual(
            summary.columns[:4].tolist(),
            ["Section", "Block", "UOM", "Lines"],
        )
        self.assertEqual(summary["UOM"].tolist(), ["Pcs", "Kg"])
        self.assertEqual(summary["Lines"].tolist(), [2, 1])
        self.assertEqual(summary["Issue Return Qty"].tolist(), [1.0, 4.0])
        self.assertTrue(
            all(isinstance(value, (int, float)) for value in summary["Issue Return Qty"])
        )
        self.assertEqual(
            summary["Receive Return Qty"].tolist(),
            ["Pcs: 3", "0 in each UOM"],
        )


if __name__ == "__main__":
    unittest.main()
