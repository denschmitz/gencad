#!/usr/bin/python
# -*- coding: utf-8 -*-
"""scope module

This module implements
    Gencad class

Example:

    #Copy gencad.py to project directory

    from gencad import Gencad
    gb = Gencad("file.cad") # returns a table
    gb.save_xl_BOM()

    print(gb.devices)

    for entry in gf.BOM:
        print("{}: {}".format(entry, gf.BOM[entry]))

Attributes:

Todo:
    * thing to do
    * another thing to do
"""

import os, sys, logging, shlex
from collections import namedtuple

import openpyxl as xl

__author__ = "Dennis Schmitz"
__copyright__ = "Copyright 2019, Harman International"
__credits__ = ["Dennis Schmitz",]
__license__ = "proprietary"
__version__ = "0.1+"
__maintainer__ = "Dennis Schmitz"
__email__ = "dennis.schmitz2@harman.com"
__status__ = "Prototype"

logger = logging.getLogger("gencad")

# pylint: disable=too-many-locals
# pylint: disable=too-many-instance-attributes
# pylint: disable=invalid-name
# pylint: disable=unused-variable

def colnum_string(n):
    string = ""
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        string = chr(65 + remainder) + string
    return string

CURVE_TYPES = ['LINE','ARC','CIRCLE','RECTANGLE']

BaseXY = namedtuple("BaseXY", "x y")
class XY(BaseXY):
    def __new__(cls, x=None, y=None):
        """Sets the underlying named tuple taking flexible input:
        anything derived from list or tuple
        a string, int, or float for either x or y
        a single string with x and y separated by a space: "x y"
        """
        if x is None:
            x, y = 0, 0
        elif y is None: # try to unpack x
            if isinstance(x, list) or isinstance(x, tuple):
                x, y = x
            elif isinstance(x, str): # x can be a string of two floats separated by space
                x, y = map(float,x.split(maxsplit=1))
            else:
                pass
            pass
        else:
            x, y = map(float, [x, y])
            
        self = super(XY, cls).__new__(cls, x, y)
        return self

BaseLine = namedtuple("BaseLine", "p0 p1")
class Line(BaseLine):
    def __new__(cls, x0=None, y0=None, x1=None, y1=None):
        self = super().__new__(cls, XY(x0, y0), XY(x1, y1))
        return self

BaseArc = namedtuple("BaseArc", "p0 p1 p2")
class Arc(BaseArc):
    def __new__(cls, x0=None, y0=None, x1=None, y1=None, x2=None, y2=None):
        self = super().__new__(cls, XY(x0, y0), XY(x1, y1), XY(x2, y2))
        return self

BaseCircle = namedtuple("BaseCircle", "c r")
class Circle(BaseCircle):
    def __new__(cls, x0=None, y0=None, r=None):
        self = super().__new__(cls, XY(x0, y0), float(r))
        return self

BaseRectangle = namedtuple("BaseRectangle", "p0 w h")
class Rectangle(BaseRectangle):
    def __new__(cls, x0=None, y0=None, w=None, h=None):
        self = super().__new__(cls, XY(x0, y0), float(w), float(h))
        return self

def get_curve(kw, params):
    if kw == "LINE":
        return Line(*params)
    elif kw == "ARC":
        return Arc(*params)
    elif kw == "CIRCLE":
        return Circle(*params)
    elif kw == "RECTANGLE":
        return Rectangle(*params)
    else:
        logger.error("oops, not a curve")

class Gencad():

    def __init__(self, path):
        self.path = path
        self.basename = os.path.basename(self.path)
        self.name, self.ext = os.path.splitext(self.basename)
        with open(self.path, "r", encoding="UTF-8") as f: # if UTF-16 doesn't work, use UTF-8
            self._lines = f.read().splitlines(False) # get all the lines with newlines stripped

        #find the start and end of all sections and make lists
        # list line numbers starting with $
        self._sect_lines = self.list_matches("$")
        # of those select the ones withOUT "END" in it for section start indices
        self._sect_starts = [i+1 for i in self._sect_lines if "$END" not in self._lines[i]]
        # of those select the ones with "END" in it for section end indices
        self._sect_ends = [i for i in self._sect_lines if "$END" in self._lines[i]]
        # do a (primitive) consistency check
        assert len(self._sect_starts) == len(self._sect_ends) #LAME
        # make a pretty list of section names
        self._sect_names = [self._lines[i].strip('$') for i in self._sect_lines if "$END" not in self._lines[i]]
        # build dict of sections start/end points
        self.sections = {}
        for i, sect_name in enumerate(self._sect_names):
            self.sections[sect_name] = (self._sect_starts[i], self._sect_ends[i])
        self.parse()
        self.check()

    @property
    def xlfilename(self):
        return os.path.splitext(self.path)[0]+".xlsx"

    @property
    def netlistfilename(self):
        return os.path.splitext(self.path)[0]+".net"

    @property
    def lines(self):
        return self._lines

    def list_matches(self, snippet, lines=None):
        """Returns list of indexes where the line starts with snippet.
        The lines list defaults to the entire set of lines.
        if passed section name, returns a sub-index
        """
        if lines is None:
            lines = self._lines

        if isinstance(lines,str): # try to find a section name
            if lines in list(self.sections):
                start, end = self.sections[lines]
                lines = self._lines[start:end]
            else:
                lines = self._lines
        l = []
        for index, line in enumerate(lines):
            if line.startswith(snippet):
                l.append(index)
        return l

    def sect_keywords(self, sectname):
        """sect_keywords returns the tokens contained within a section.
        Useful for exploring the innards of the GENCAD"""
        if sectname in self.sections:
            start, end = self.sections[sectname]
            keywords = set()
            for i in range(start, end):
                kw = self._lines[i].split()[0]
                keywords.add(kw)
            return keywords
        else:
            logger.warning("No section: {}".format(sectname))
            return None

    def print_all_sect_keywords(self):
        """Prints all the keywords contained in each section.
        Useful for exploring a GENCAD structure"""
        for sect in self.sections:
            keywords = self.sect_keywords(sect)
            print("{}: {}".format(sect,keywords))

    def get_curves(self, i):
        curves = []
        while (self._lines[i].split()[0] in CURVE_TYPES):
            kw, *params = self._lines[i].split()
            curves.append(get_curve(kw, params))
            i += 1
        return curves

    def parse(self):
        for sect in list(self.sections):
            start, end = self.sections[sect] # the sections dict contains (start,end) line numbers
            if sect == "HEADER":
                self._header = self._lines[start:end]
                self.header = {}
                for l in self._header:
                    kw, val = l.split(maxsplit=1)
                    self.header[kw] = val.strip('"')
                # tweak the specials
                self.header["ORIGIN"] = XY(self.header["ORIGIN"]) # coerce to XY data type
                logger.info("Found {} header parameters".format(len(self.header)))
            elif sect == "BOARD":
                """Format of BOARD section is
                {list of curve elements}
                ARTWORK [artworkname] [layername]
                FILLED [YES|NO]
                {list of curve elements}
                """
                self._board = self._lines[start:end]
                artworks = {} # {"artwork1": (curvelist, FILLED, LAYER)} !curvelist should be closed!
                cutouts = {}
                i = start
                curves = self.get_curves(i)
                i += len(curves)
                artworks['0'] = (curves, False, '0')

                while (i<end):
                    kw, *params = self._lines[i].split()
                    if kw == "ARTWORK":
                        artwork_name = params[0]
                        artwork_layer = params[1]
                        filled_kw, filled_param = self._lines[i+1].split(maxsplit=1)
                        if filled_kw == "FILLED":
                            assert filled_param == "YES" # it's always yes or missing
                            i += 2
                        else:
                            i += 1
                        #print(self._lines[i])
                        #print(self._lines[i+1])
                        curves = self.get_curves(i)
                        i += len(curves)
                        artworks[artwork_name] = (curves, True if filled_param=="YES" else False, artwork_layer)

                    elif kw == "CUTOUT":
                        cutout_name = params[0]
                        i += 1
                        curves = self.get_curves(i)
                        i += len(curves)
                        cutouts[cutout_name] = (curves,)
                    else:
                        logger.error("board doesn't parse")
                        pass

                self.board = artworks, cutouts
                logger.info("Found {} board artworks and {} board cutouts".format(len(artworks),len(cutouts)))
            elif sect == "PADS":
                """ Structure is:

                PAD "<padname>" shapetype -1
                {any number of curves}
                """
                self._pads = self._lines[start:end]
                i = start
                self.pads = {}
                while i<end:
                    kw, padname, shapetype, p0 = shlex.split(self._lines[i])
                    assert kw == 'PAD', "was " + kw
                    p0 = float(p0)
                    i += 1
                    curves = self.get_curves(i)
                    i += len(curves)
                    self.pads[padname] = (curves, shapetype, p0)
                logger.info("Found {} pads".format(len(self.pads)))
            elif sect == "PADSTACKS":
                """ Structure:
                PADSTACK <stackname> p0'
                PAD <padname> <layer> x y'
                PAD <padname> <layer> x y'
                ...
                """
                self._padstacks = self._lines[start:end]
                i = start
                self.padstacks = {}
                while i<end:
                    kw, stackname, p0 = shlex.split(self._lines[i])
                    assert kw == 'PADSTACK', "was " + kw
                    p0 = float(p0)
                    i += 1
                    padlist = []
                    while (self._lines[i].split()[0] == 'PAD'):
                        kw, padname, layer, *xy = shlex.split(self._lines[i])
                        padlist.append( (padname, layer, XY(xy)) )
                        i += 1
                    self.padstacks[stackname] = (padlist, p0)
                logger.info("Found {} padstacks".format(len(self.padstacks)))

            elif sect == "ARTWORKS":
                self._artworks = self._lines[start:end]
            elif sect == "SHAPES":
                """
                SHAPE <shapename>
                {list of curve elements}
                INSERT SMD
                {pinlist}
                {fidlist}
                HEIGHT <height>

                PIN <pinname> <padname>x y [TOP|BOTTOM] rot p0}
                ...
                """
                self._shapes = self._lines[start:end]
                self.shapes = {}
                i=start
                while i<end:
                    kw, shapename = shlex.split(self._lines[i])
                    assert kw == 'SHAPE', "was {}".format(kw)
                    i += 1
                    curves = self.get_curves(i)
                    i += len(curves)
                    kw, insertname = shlex.split(self._lines[i])
                    assert kw == 'INSERT', "was {}".format(kw)
                    i += 1
                    pins = {}
                    while (self._lines[i].split()[0] == 'PIN'):
                        kw, pinname, padname, x, y, side, rot, mirrory = shlex.split(self._lines[i])
                        #print(kw, pinname, padname, x, y, side, rot, mirrory)
                        rot = float(rot)
                        pins[pinname] = (padname, XY(x,y), side, rot, mirrory)
                        i += 1

                    fids = {}
                    while (self._lines[i].split()[0] == 'FID'):
                        kw, pinname, padname, x, y, side, rot, mirrory = shlex.split(self._lines[i])
                        #print(kw, pinname, padname, x, y, side, rot, mirrory)
                        rot = float(rot)
                        fids[pinname] = (padname, XY(x,y), side, rot, mirrory)
                        i += 1

                    kw, height = shlex.split(self._lines[i])
                    assert kw == 'HEIGHT', "was {}".format(kw)
                    i += 1
                    self.shapes[shapename] = (curves,insertname,pins,fids,height)
                logger.info("Found {} shapes".format(len(self.shapes)))

            elif sect == "DEVICES": # 'DEVICE', 'TYPE', 'PART', 'DESC'
                self._devices = self._lines[start:end]
                self.devices = {}
                i = start
                while i<end:
                    kw, device = shlex.split(self._lines[i])
                    assert kw == "DEVICE", kw
                    i += 1
                    kw, part = shlex.split(self._lines[i])
                    assert kw == "PART", kw
                    i += 1
                    kw, type = shlex.split(self._lines[i])
                    assert kw == "TYPE", kw
                    i += 1
                    kw, desc = shlex.split(self._lines[i])
                    assert kw == "DESC", kw
                    i += 1
                    self.devices[device] = (part, type, desc)
                logger.info("Found {} devices".format(len(self.devices)))
            elif sect == "COMPONENTS":
                """section format:
                COMPONENT <refdes>
                DEVICE <devicename>
                PLACE <x> <y>
                LAYER [TOP|BOTTOM]
                ROTATION <rot>
                SHAPE <shapename> <mirrorx> <flip>
                """
                self._components = self._lines[start:end]
                self.components = {}
                i = start
                while i<end:
                    #print(self._lines[i])
                    kw, compname = shlex.split(self._lines[i])
                    assert kw == "COMPONENT", kw
                    i += 1
                    kw, devicename = shlex.split(self._lines[i])
                    assert kw == "DEVICE", kw
                    i += 1
                    kw, x, y = shlex.split(self._lines[i])
                    assert kw == "PLACE", kw
                    i += 1
                    kw, layer = shlex.split(self._lines[i])
                    assert kw == "LAYER", kw
                    i += 1
                    kw, rot = shlex.split(self._lines[i])
                    assert kw == "ROTATION", kw
                    i += 1
                    kw, shapename, mirrorx, flip = shlex.split(self._lines[i])
                    assert kw == "SHAPE", kw
                    i += 1
                    self.components[compname] = (devicename, XY(x,y), layer, rot, shapename, mirrorx == 'MIRRORX', flip == 'FLIP')
                logger.info("Found {} components".format(len(self.components)))
            elif sect == "SIGNALS":
                """this is the netlist
                format is a single SIGNAL token followed by multiple pins on the node

                SIGNAL <netname>
                NODE <RefDes> <PinName>
                NODE <RefDes> <PinName>
                ...

                Each net is stored in a dictionary by netname containing a list of
                pins. refdes indexes into components table.
                {netname:[(refdes,pinname),(refdes,pinname),],}

                TODO: check consistency with components.
                """
                self._signals = self._lines[start:end]
                i = start
                self.signals = {}
                while i<end:
                    kw, netname = self._lines[i].split() # crash if too many params
                    assert kw == "SIGNAL", "was {}".format(kw)
                    i += 1
                    pinlist = []
                    while self._lines[i].split()[0] == "NODE":
                        pinlist.append( tuple(self._lines[i].split()[1:]) )
                        i += 1
                    self.signals[netname] = pinlist
                logger.info("Found {} nets".format(len(self.signals)))

            elif sect == "TRACKS":
                self._tracks = self._lines[start:end]
            elif sect == "LAYERS":
                self._layers = self._lines[start:end]
                self.layersets = {}
                for i in range(start,end):
                    kw, name = self._lines[i].split(maxsplit=1)
                    if kw == "LAYERSET":
                        layerset_name = name
                        self.layersets[layerset_name] = []
                    if kw == "LAYER":
                        self.layersets[layerset_name].append(name)
                logger.info("Found {} layersets".format(len(self.layersets)))
                logger.info("Found {} layers on {}".format(len(self.layersets[layerset_name]), layerset_name))

            elif sect == "ROUTES":
                self._routes = self._lines[start:end]
            elif sect == "MECH":
                self._mech = self._lines[start:end]
            elif sect == "TESTPINS":
                self._testpins = self._lines[start:end]
            elif sect == "POWERPINS":
                self._powerpins = self._lines[start:end]

    @property
    def layers(self): # returns the layers from the first layerset (which is usually all of them)
        return self.layersets[list(self.layersets)[0]]

    @property
    def BOM(self):
        """Get a dictionary of BOM entries indexed by the refdes strings.
        Entry 0 (numeric) is the fieldname strings and the only numeric
        dictionary entry.
        Don't include unplaced parts
        Does not include test points (MPxx, HPxx and BRxx)
        Does not include part numbers starting with 0000 (not orderable parts)
        """
        the_BOM = {}
        for refdes in list(self.components):
            (device, (x, y), layer, rot, shape, mirrorx, flip) = self.components[refdes]
            if device == 'Unplaced': # reject "Unplaced"
                logger.debug("skipping {}: not placed".format(refdes))
            elif refdes[0:2] in ['MP', 'HP', 'BR']: # reject test points MPxx and HPxx and BRxx
                logger.debug("skipping {}: test point".format(refdes))
            elif device[0:4] == '0000': # reject part numbers starting with "0000
                logger.debug("skipping {}: {} not orderable part".format(refdes,device))
            else:
                try:
                    part, the_type, desc = self.devices[device]
                except: # this should error out but be graceful this time
                    part, the_type, desc = "#N/A", "#N/A", "#N/A"
                the_BOM[refdes] = (device,part,the_type,desc,layer,x,y,rot,shape,mirrorx,flip)
                the_BOM['0'] = ('RefDes', 'Device', 'PartNum', 'Type', 'Description (SAP)', "Side", "X", "Y", "Rotation", "Shape (Footprint)", "MirrorX", "Flip")
            pass
        return the_BOM

    def save_xl_BOM(self):
        """Saves a BOM in xlsx format"""
        wb = xl.Workbook()
        ws = wb.active
        ws.title = "REF_"+self.name
        the_BOM = self.BOM # create a variable because self.BOM is created on the fly
        table_headers = the_BOM['0']
        table_width = len(table_headers)
        ws.append(table_headers)
        for item in list(sorted(the_BOM)): # write the dictionary items to the sheet
            if item != '0':
                ws.append([item, *the_BOM[item]]) # todo check BOM item fields against field_names length
                assert(len(the_BOM[item]) == table_width-1)

        # wrap table around it because I like tables
        tableRange = "A1:{}{}".format(colnum_string(table_width), len(the_BOM))
        tab = xl.worksheet.table.Table(displayName=ws.title, ref=tableRange)
        ws.add_table(tab)
        wb.save(self.xlfilename)
        logger.info("BOM saved to:{}".format(self.xlfilename))
        return

    @property
    def netlist(self):
        """generate a netlist in the form:
        <netname>:<refdes>_<pinname>,<refdes>_<pinname>,...
        """
        the_netlist = []
        for net in self.signals:
            pins = []
            for node in self.signals[net]:
                pins.append("_".join(node))
            line = "{}:{}".format(net,",".join(pins))
            the_netlist.append(line)
        return the_netlist

    def save_netlist(self, fn=None):
        if fn is None:
            fn = self.netlistfilename
        with open(fn, "w", encoding="UTF-8") as f: # if UTF-16 doesn't work, use UTF-8
            for line in self.netlist:
                f.write(line + "\n")
        logger.info("Netlist saved to:{}".format(fn))

    def check(self):
        for comp in self.components:
            device, PLACE, LAYER, ROTATION, shape, MIRRORX, FLIP = self.components[comp]
            if not shape in self.shapes:
                logger.warning("Component {} references nonexistent shape {}".format(comp,shape))
            if device != 'Unplaced':
                if not device in self.devices:
                    logger.warning("Component {} references nonexistent device {}".format(comp,device))
                pass
        for stackname in self.padstacks:
            padlist, p0 = self.padstacks[stackname]
            for (padname, layer, place) in padlist:
                if not padname in self.pads:
                    logger.warning("Padstack {} references nonexistent pad {}".format(stackname,padname))
                pass
        for shape in self.shapes:
            # TODO: check that pins reference valid pad names
            # TODO: check that fiducials reference valid pad names
            pass
        for sig in self.signals:
            # TODO: check that each node references valid device
            # TODO: check that each node references valid pinname
            pass

if __name__ == "__main__":

    print(sys.argv)

    print(len(sys.argv))
    for f in sys.argv[1:]:
        print(f)
        gf = Gencad(f)
        gf.save_xl_BOM()
        gf.save_netlist()
