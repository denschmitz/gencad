# gencad

`gencad.py` is a small single-file utility for reading Mentor-style GENCAD files and extracting:

- a flattened text netlist
- an Excel BOM
- component, device, pad, padstack, shape, layer, and basic geometry data for downstream inspection

The parser was written around real Expedition exports rather than the full GENCAD specification. It is best treated as a pragmatic importer for a known legacy format.

## Repository layout

- [gencad.py](/C:/Data/Jupyter/gencad/gencad.py) is the active parser and command-line utility.
- [test/3258998.cad](/C:/Data/Jupyter/gencad/test/3258998.cad) is the example input used for regression checks.
- [test/3258998.net](/C:/Data/Jupyter/gencad/test/3258998.net) is the expected netlist output for that sample.
- [KNOWN_GAPS.md](/C:/Data/Jupyter/gencad/KNOWN_GAPS.md) tracks the intentional limitations that remain.
- [archive/gencad-dev.py](/C:/Data/Jupyter/gencad/archive/gencad-dev.py) keeps the older development copy out of the main surface area.

## Usage

From Python:

```python
from gencad import Gencad

board = Gencad("test/3258998.cad")
print(len(board.components))
print(board.netlist[0])
board.save_netlist()
board.save_xl_BOM()
```

From the command line:

```powershell
python .\gencad.py .\test\3258998.cad
```

That writes `test/3258998.net` and `test/3258998.xlsx` next to the source file unless you call the save methods with explicit output paths.

## Dependency note

- `openpyxl` is required only for Excel output.
- Netlist parsing and most library use now work without `openpyxl` installed.

## What is parsed

Structured parsing is implemented for:

- `HEADER`
- `BOARD`
- `PADS`
- `PADSTACKS`
- `SHAPES`
- `DEVICES`
- `COMPONENTS`
- `SIGNALS`
- `LAYERS`

These sections are preserved as raw lines but not further interpreted:

- `ARTWORKS`
- `TRACKS`
- `ROUTES`
- `MECH`
- `TESTPINS`
- `POWERPINS`

## Maintenance notes

- The public attribute layout is intentionally conservative so older scripts can keep working.
- `check()` logs cross-reference problems but does not try to repair malformed data.
- The BOM intentionally excludes unplaced parts, common test point prefixes, and device codes that begin with `0000`.

## Verification

Run the built-in regression checks with:

```powershell
python -m unittest discover -s test -p "test_*.py"
```

The tests verify the parser against the sample CAD file and compare the generated netlist to the checked-in reference output.
