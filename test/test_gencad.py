"""Regression checks for the legacy GENCAD parser."""

import logging
from pathlib import Path
import unittest

from gencad import Gencad, XY


ROOT = Path(__file__).resolve().parents[1]
SAMPLE_CAD = ROOT / "test" / "3258998.cad"
SAMPLE_NET = ROOT / "test" / "3258998.net"


class GencadRegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        logging.getLogger("gencad").setLevel(logging.ERROR)
        cls.board = Gencad(str(SAMPLE_CAD))

    def test_header_origin_is_xy(self):
        self.assertIsInstance(self.board.header["ORIGIN"], XY)

    def test_sample_counts_are_stable(self):
        self.assertEqual(len(self.board.devices), 414)
        self.assertEqual(len(self.board.components), 2674)
        self.assertEqual(len(self.board.signals), 1724)
        self.assertEqual(len(self.board.shapes), 330)
        self.assertEqual(len(self.board.BOM) - 1, 1726)

    def test_netlist_matches_reference_file(self):
        expected = SAMPLE_NET.read_text(encoding="utf-8").splitlines()
        self.assertEqual(self.board.netlist, expected)

    def test_bom_has_expected_columns(self):
        self.assertEqual(
            self.board.BOM["0"],
            [
                "RefDes",
                "Device",
                "PartNum",
                "Type",
                "Description (SAP)",
                "Side",
                "X",
                "Y",
                "Rotation",
                "Shape (Footprint)",
                "MirrorX",
                "Flip",
                "Part Number",
                "Part Name",
                "Description",
                "Assy side",
                "Cell Name",
            ],
        )

    def test_save_netlist_writes_expected_content(self):
        net_path = ROOT / "test" / "_netlist_test_output.net"
        try:
            self.board.save_netlist(str(net_path))
            actual = net_path.read_text(encoding="utf-8").splitlines()
        finally:
            if net_path.exists():
                net_path.unlink()
        expected = SAMPLE_NET.read_text(encoding="utf-8").splitlines()
        self.assertEqual(actual, expected)


if __name__ == "__main__":
    unittest.main()
