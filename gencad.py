#!/usr/bin/python
# -*- coding: utf-8 -*-
"""GENCAD parser focused on BOM and netlist extraction.

The parser was built around Mentor Expedition generated GENCAD files. It
captures the sections needed to extract part lists, netlists, pad stacks,
footprints, and basic board geometry. Sections that are not needed for those
outputs are still preserved as raw text on the ``Gencad`` instance.

Typical command-line usage:

    python gencad.py board.cad

Typical library usage:

    from gencad import Gencad

    board = Gencad("board.cad")
    board.save_xl_BOM()
    board.save_netlist()
"""

from __future__ import annotations

import logging
import os
import shlex
import sys
from collections import namedtuple

try:
    import openpyxl as xl
except ImportError:  # pragma: no cover - exercised in environments without openpyxl
    xl = None

__author__ = "Dennis Schmitz"
__copyright__ = "Copyright 2019, Dennis Schmitz"
__credits__ = ["Dennis Schmitz"]
__license__ = "proprietary"
__version__ = "0.2"
__maintainer__ = "Dennis Schmitz"
__email__ = "den@positron.net"
__status__ = "Maintenance"

__all__ = [
    "Gencad",
    "XY",
    "Line",
    "Arc",
    "Circle",
    "Rectangle",
    "colnum_string",
    "autofit",
]

logger = logging.getLogger("gencad")

CURVE_TYPES = ("LINE", "ARC", "CIRCLE", "RECTANGLE")
BOM_ATTRIBUTES = ("Part Number", "Part Name", "Description", "Assy side", "Cell Name")


def colnum_string(n):
    """Convert a 1-based column number to Excel's letter form."""
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string


def _require_openpyxl():
    if xl is None:
        raise RuntimeError(
            "openpyxl is required for Excel BOM output. "
            "Install openpyxl to use BOMwb or save_xl_BOM()."
        )
    return xl


def autofit(worksheet):
    """Approximate Excel autofit for plain text cell contents."""
    _require_openpyxl()
    column_widths = {}
    for row in worksheet.iter_rows(values_only=True):
        for index, cell in enumerate(row, start=1):
            value = "" if cell is None else str(cell)
            column_widths[index] = max(column_widths.get(index, 0), len(value))

    for index, width in column_widths.items():
        worksheet.column_dimensions[colnum_string(index)].width = width


# Immutable geometry containers keep memory use low when a file contains many
# repeated outline primitives.
BaseXY = namedtuple("BaseXY", "x y")


class XY(BaseXY):
    """Store a point as ``(x, y)`` with flexible constructor input."""

    def __new__(cls, x=None, y=None):
        if x is None:
            x, y = 0.0, 0.0
        elif y is None:
            if isinstance(x, (list, tuple)):
                x, y = x
            elif isinstance(x, str):
                x, y = map(float, x.split(maxsplit=1))
            else:
                raise TypeError("XY requires a pair of values or a space-separated string")
        else:
            x, y = x, y

        return super().__new__(cls, float(x), float(y))


BaseLine = namedtuple("BaseLine", "p0 p1")


class Line(BaseLine):
    """Store a line segment as two points."""

    def __new__(cls, x0, y0, x1, y1):
        return super().__new__(cls, XY(x0, y0), XY(x1, y1))


BaseArc = namedtuple("BaseArc", "p0 p1 p2")


class Arc(BaseArc):
    """Store three points that define an arc in the source format."""

    def __new__(cls, x0, y0, x1, y1, x2, y2):
        return super().__new__(cls, XY(x0, y0), XY(x1, y1), XY(x2, y2))


BaseCircle = namedtuple("BaseCircle", "c r")


class Circle(BaseCircle):
    """Store a circle center point and radius."""

    def __new__(cls, x0, y0, r):
        return super().__new__(cls, XY(x0, y0), float(r))


BaseRectangle = namedtuple("BaseRectangle", "p0 w h")


class Rectangle(BaseRectangle):
    """Store a rectangle base point plus width and height."""

    def __new__(cls, x0, y0, w, h):
        return super().__new__(cls, XY(x0, y0), float(w), float(h))


def get_curve(keyword, params):
    """Create the matching geometry object for a curve record."""
    if keyword == "LINE":
        return Line(*params)
    if keyword == "ARC":
        return Arc(*params)
    if keyword == "CIRCLE":
        return Circle(*params)
    if keyword == "RECTANGLE":
        return Rectangle(*params)
    raise ValueError(f"Unsupported curve keyword: {keyword}")


class Gencad:
    """Load a GENCAD file into data structures useful for extraction.

    Public attributes mirror the original utility so existing scripts can keep
    using it. The most commonly used properties are ``components``, ``devices``,
    ``signals``, ``BOM``, and ``netlist``.
    """

    def __init__(self, path):
        self._path = path
        self.path = os.path.abspath(path)
        with open(self.path, "r", encoding="UTF-8") as handle:
            self._lines = handle.read().splitlines(False)

        self._sect_lines = self.list_matches("$")
        self._sect_starts = [
            index + 1 for index in self._sect_lines if "$END" not in self._lines[index]
        ]
        self._sect_ends = [
            index for index in self._sect_lines if "$END" in self._lines[index]
        ]
        if len(self._sect_starts) != len(self._sect_ends):
            raise ValueError("GENCAD section start and end counts do not match")

        self._sect_names = [
            self._lines[index].strip("$")
            for index in self._sect_lines
            if "$END" not in self._lines[index]
        ]
        self.sections = {}
        for index, section_name in enumerate(self._sect_names):
            self.sections[section_name] = (self._sect_starts[index], self._sect_ends[index])

        self.parse()
        self.check()

    @property
    def name(self):
        return os.path.splitext(self.basename)[0]

    @property
    def ext(self):
        return os.path.splitext(self.basename)[1]

    @property
    def basename(self):
        return os.path.basename(self.path)

    @property
    def xlfilename(self):
        return os.path.splitext(self.path)[0] + ".xlsx"

    @property
    def netlistfilename(self):
        return os.path.splitext(self.path)[0] + ".net"

    @property
    def lines(self):
        """Return the raw file lines without newline characters."""
        return self._lines

    def _invalidate_cache(self):
        for attr_name in ("_BOM", "_netlist", "_wb"):
            if hasattr(self, attr_name):
                delattr(self, attr_name)

    def _keyword_at(self, index):
        if index >= len(self._lines):
            return None
        parts = self._lines[index].split(maxsplit=1)
        if not parts:
            return None
        return parts[0]

    def list_matches(self, snippet, lines=None):
        """Return indexes for lines that start with ``snippet``.

        ``lines`` may be either a list of lines or a section name.
        """
        if lines is None:
            lines = self._lines
        elif isinstance(lines, str):
            if lines in self.sections:
                start, end = self.sections[lines]
                lines = self._lines[start:end]
            else:
                lines = self._lines

        matches = []
        for index, line in enumerate(lines):
            if line.startswith(snippet):
                matches.append(index)
        return matches

    def sect_keywords(self, sectname):
        """Return the set of leading tokens found in a section."""
        if sectname not in self.sections:
            logger.warning("No section named %s", sectname)
            return None

        start, end = self.sections[sectname]
        keywords = set()
        for index in range(start, end):
            parts = self._lines[index].split()
            if parts:
                keywords.add(parts[0])
        return keywords

    def print_all_sect_keywords(self):
        """Print the leading tokens found in every section."""
        for section_name in self.sections:
            print(f"{section_name}: {self.sect_keywords(section_name)}")

    def get_curves(self, index):
        """Return consecutive curve objects starting at ``index``."""
        curves = []
        while index < len(self._lines) and self._keyword_at(index) in CURVE_TYPES:
            keyword, *params = self._lines[index].split()
            curves.append(get_curve(keyword, params))
            index += 1
        return curves

    def parse(self):
        """Parse raw section text into the public data structures."""
        self._invalidate_cache()

        for section_name, (start, end) in self.sections.items():
            if section_name == "HEADER":
                self._header = self._lines[start:end]
                self.header = {}
                for line in self._header:
                    keyword, value = line.split(maxsplit=1)
                    self.header[keyword] = value.strip('"')
                if "ORIGIN" in self.header:
                    self.header["ORIGIN"] = XY(self.header["ORIGIN"])
                logger.info("Found %s header parameters", len(self.header))

            elif section_name == "BOARD":
                self._board = self._lines[start:end]
                artworks = {}
                cutouts = {}
                index = start
                curves = self.get_curves(index)
                index += len(curves)
                artworks["0"] = (curves, False, "0")

                while index < end:
                    keyword, *params = self._lines[index].split()
                    if keyword == "ARTWORK":
                        artwork_name, artwork_layer = params
                        filled = False
                        if self._keyword_at(index + 1) == "FILLED":
                            _, filled_param = self._lines[index + 1].split(maxsplit=1)
                            filled = filled_param == "YES"
                            index += 2
                        else:
                            index += 1
                        curves = self.get_curves(index)
                        index += len(curves)
                        artworks[artwork_name] = (curves, filled, artwork_layer)
                    elif keyword == "CUTOUT":
                        cutout_name = params[0]
                        index += 1
                        curves = self.get_curves(index)
                        index += len(curves)
                        cutouts[cutout_name] = (curves,)
                    else:
                        raise ValueError(f"Unsupported BOARD record: {self._lines[index]}")

                self.board = artworks, cutouts
                logger.info(
                    "Found %s board artworks and %s board cutouts",
                    len(artworks),
                    len(cutouts),
                )

            elif section_name == "PADS":
                self._pads = self._lines[start:end]
                self.pads = {}
                index = start
                while index < end:
                    keyword, padname, shapetype, p0 = shlex.split(self._lines[index])
                    assert keyword == "PAD", f"was {keyword}"
                    index += 1
                    curves = self.get_curves(index)
                    index += len(curves)
                    self.pads[padname] = (curves, shapetype, float(p0))
                logger.info("Found %s pads", len(self.pads))

            elif section_name == "PADSTACKS":
                self._padstacks = self._lines[start:end]
                self.padstacks = {}
                index = start
                while index < end:
                    keyword, stackname, p0 = shlex.split(self._lines[index])
                    assert keyword == "PADSTACK", f"was {keyword}"
                    index += 1
                    padlist = []
                    while self._keyword_at(index) == "PAD":
                        _, padname, layer, *xy = shlex.split(self._lines[index])
                        padlist.append((padname, layer, XY(xy)))
                        index += 1
                    self.padstacks[stackname] = (padlist, float(p0))
                logger.info("Found %s padstacks", len(self.padstacks))

            elif section_name == "ARTWORKS":
                self._artworks = self._lines[start:end]

            elif section_name == "SHAPES":
                self._shapes = self._lines[start:end]
                self.shapes = {}
                index = start
                while index < end:
                    keyword, shapename = shlex.split(self._lines[index])
                    assert keyword == "SHAPE", f"was {keyword}"
                    index += 1

                    curves = self.get_curves(index)
                    index += len(curves)

                    keyword, insertname = shlex.split(self._lines[index])
                    assert keyword == "INSERT", f"was {keyword}"
                    index += 1

                    pins = {}
                    while self._keyword_at(index) == "PIN":
                        _, pinname, padname, x, y, side, rot, mirrory = shlex.split(
                            self._lines[index]
                        )
                        pins[pinname] = (padname, XY(x, y), side, float(rot), mirrory)
                        index += 1

                    fids = {}
                    while self._keyword_at(index) == "FID":
                        _, pinname, padname, x, y, side, rot, mirrory = shlex.split(
                            self._lines[index]
                        )
                        fids[pinname] = (padname, XY(x, y), side, float(rot), mirrory)
                        index += 1

                    keyword, height = shlex.split(self._lines[index])
                    assert keyword == "HEIGHT", f"was {keyword}"
                    index += 1

                    attribs = {}
                    while self._keyword_at(index) == "ATTRIBUTE":
                        _, attr_type, name, value = shlex.split(self._lines[index])
                        assert attr_type == "COMP_ATTR", f"was {attr_type}"
                        attribs[name.strip('"')] = value.strip('"')
                        index += 1

                    self.shapes[shapename] = (curves, insertname, pins, fids, height, attribs)
                logger.info("Found %s shapes", len(self.shapes))

            elif section_name == "DEVICES":
                self._devices = self._lines[start:end]
                self.devices = {}
                index = start
                while index < end:
                    keyword, device = shlex.split(self._lines[index])
                    assert keyword == "DEVICE", keyword
                    index += 1
                    keyword, part = shlex.split(self._lines[index])
                    assert keyword == "PART", keyword
                    index += 1
                    keyword, device_type = shlex.split(self._lines[index])
                    assert keyword == "TYPE", keyword
                    index += 1
                    keyword, desc = shlex.split(self._lines[index])
                    assert keyword == "DESC", keyword
                    index += 1
                    self.devices[device] = (part, device_type, desc)
                logger.info("Found %s devices", len(self.devices))

            elif section_name == "COMPONENTS":
                self._components = self._lines[start:end]
                self.components = {}
                index = start
                while index < end:
                    keyword, compname = shlex.split(self._lines[index])
                    assert keyword == "COMPONENT", keyword
                    index += 1
                    keyword, devicename = shlex.split(self._lines[index])
                    assert keyword == "DEVICE", keyword
                    index += 1
                    keyword, x, y = shlex.split(self._lines[index])
                    assert keyword == "PLACE", keyword
                    index += 1
                    keyword, layer = shlex.split(self._lines[index])
                    assert keyword == "LAYER", keyword
                    index += 1
                    keyword, rot = shlex.split(self._lines[index])
                    assert keyword == "ROTATION", keyword
                    index += 1
                    keyword, shapename, mirrorx, flip = shlex.split(self._lines[index])
                    assert keyword == "SHAPE", keyword
                    index += 1

                    attribs = {}
                    while self._keyword_at(index) == "ATTRIBUTE":
                        _, attr_type, name, value = shlex.split(self._lines[index])
                        assert attr_type == "COMP_ATTR", f"was {attr_type}"
                        attribs[name.strip('"')] = value.strip('"')
                        index += 1

                    self.components[compname] = (
                        devicename,
                        XY(x, y),
                        layer,
                        float(rot),
                        shapename,
                        mirrorx == "MIRRORX",
                        flip == "FLIP",
                        attribs,
                    )
                logger.info("Found %s components", len(self.components))

            elif section_name == "SIGNALS":
                self._signals = self._lines[start:end]
                self.signals = {}
                index = start
                while index < end:
                    keyword, netname = self._lines[index].split()
                    assert keyword == "SIGNAL", f"was {keyword}"
                    index += 1
                    pinlist = []
                    while self._keyword_at(index) == "NODE":
                        pinlist.append(tuple(self._lines[index].split()[1:]))
                        index += 1
                    self.signals[netname] = pinlist
                logger.info("Found %s nets", len(self.signals))

            elif section_name == "TRACKS":
                self._tracks = self._lines[start:end]

            elif section_name == "LAYERS":
                self._layers = self._lines[start:end]
                self.layersets = {}
                layerset_name = None
                for index in range(start, end):
                    keyword, name = self._lines[index].split(maxsplit=1)
                    if keyword == "LAYERSET":
                        layerset_name = name
                        self.layersets[layerset_name] = []
                    elif keyword == "LAYER" and layerset_name is not None:
                        self.layersets[layerset_name].append(name)
                logger.info("Found %s layersets", len(self.layersets))
                if self.layersets:
                    first_layerset = next(iter(self.layersets))
                    logger.info(
                        "Found %s layers on %s",
                        len(self.layersets[first_layerset]),
                        first_layerset,
                    )

            elif section_name == "ROUTES":
                self._routes = self._lines[start:end]

            elif section_name == "MECH":
                self._mech = self._lines[start:end]

            elif section_name == "TESTPINS":
                self._testpins = self._lines[start:end]

            elif section_name == "POWERPINS":
                self._powerpins = self._lines[start:end]

    @property
    def layers(self):
        """Return the first layerset, which is usually the full board stackup."""
        return self.layersets[next(iter(self.layersets))]

    @property
    def BOM(self):
        """Return the bill of materials keyed by reference designator.

        The ``'0'`` entry contains column headings. This intentionally filters out
        unplaced parts, test points, and non-orderable items that start with
        ``0000``.
        """
        if not hasattr(self, "_BOM"):
            self._BOM = {
                "0": [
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
                    *BOM_ATTRIBUTES,
                ]
            }
            for refdes, component in self.components.items():
                device, (x, y), layer, rot, shape, mirrorx, flip, attribs, *_ = component
                comp_vals = [attribs.get(name) for name in BOM_ATTRIBUTES]

                if device == "Unplaced":
                    logger.debug("Skipping %s because it is not placed", refdes)
                    continue
                if refdes[:2] in ("MP", "HP", "BR"):
                    logger.debug("Skipping %s because it is treated as a test point", refdes)
                    continue
                if device[:4] == "0000":
                    logger.debug("Skipping %s because %s is not orderable", refdes, device)
                    continue

                try:
                    part, device_type, desc = self.devices[device]
                except KeyError:
                    part, device_type, desc = "#N/A", "#N/A", "#N/A"

                self._BOM[refdes] = [
                    device,
                    part,
                    device_type,
                    desc,
                    layer,
                    x,
                    y,
                    rot,
                    shape,
                    mirrorx,
                    flip,
                    *comp_vals,
                ]
        return self._BOM

    @property
    def BOMwb(self):
        workbook_module = _require_openpyxl()
        if not hasattr(self, "_wb"):
            self._wb = workbook_module.Workbook()
            worksheet = self._wb.active
            worksheet.title = "GEN_" + self.name
            worksheet.append(self.BOM["0"])
            for refdes, values in self.BOM.items():
                if refdes != "0":
                    worksheet.append([refdes, *values])

            table_range = f"A1:{colnum_string(worksheet.max_column)}{worksheet.max_row}"
            table = workbook_module.worksheet.table.Table(
                displayName=worksheet.title,
                ref=table_range,
            )
            worksheet.add_table(table)
        return self._wb

    def save_xl_BOM(self, fn=None):
        """Save the BOM workbook as ``.xlsx``."""
        if fn is None:
            fn = self.xlfilename
        self.BOMwb.save(fn)

    @property
    def netlist(self):
        """Return netlist rows in ``net:refdes_pin,refdes_pin`` form."""
        if not hasattr(self, "_netlist"):
            self._netlist = []
            for netname, nodes in self.signals.items():
                pins = ["_".join(node) for node in nodes]
                self._netlist.append(f"{netname}:{','.join(pins)}")
        return self._netlist

    def save_netlist(self, fn=None):
        """Save the flattened netlist text file."""
        if fn is None:
            fn = self.netlistfilename
        with open(fn, "w", encoding="UTF-8") as handle:
            for line in self.netlist:
                handle.write(line + "\n")
        logger.info("Netlist saved to: %s", fn)

    def check(self):
        """Log cross-reference problems found in the parsed data."""
        for compname, component in self.components.items():
            device, _, _, _, shape, *_ = component
            if shape not in self.shapes:
                logger.warning(
                    "Component %s references nonexistent shape %s",
                    compname,
                    shape,
                )
            if device != "Unplaced" and device not in self.devices:
                logger.warning(
                    "Component %s references nonexistent device %s",
                    compname,
                    device,
                    )

        for stackname, (padlist, _) in self.padstacks.items():
            for padname, _, _ in padlist:
                if padname not in self.pads:
                    logger.warning(
                        "Padstack %s references nonexistent pad %s",
                        stackname,
                        padname,
                    )


def main(argv=None):
    """CLI entry point."""
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        print("Usage: python gencad.py <file.cad> [more files.cad]")
        return 1

    for filename in argv:
        board = Gencad(filename)
        board.save_xl_BOM()
        board.save_netlist()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
