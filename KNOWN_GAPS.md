# Known Gaps

This utility is considered complete for its original purpose: extracting BOM and netlist data from known-good Mentor-style GENCAD exports. The items below are the intentional limits that still remain.

- The parser targets a legacy Expedition-flavored GENCAD export, not the full published GENCAD ecosystem.
- `ARTWORKS`, `TRACKS`, `ROUTES`, `MECH`, `TESTPINS`, and `POWERPINS` are preserved as raw lines but are not semantically parsed.
- `check()` validates component-to-device, component-to-shape, and padstack-to-pad references only. It does not attempt full schema validation.
- The sample board still contains a small number of component records that reference device IDs missing from the `DEVICES` section. The parser logs those warnings but leaves the data intact.
- Excel BOM generation requires `openpyxl`. Netlist parsing and general inspection do not.
