# Visio Roundtrip

[简体中文](README.md) · [MIT](LICENSE)

Batch-convert Visio drawings and check what survives a save and reopen. Each native conversion compares page and shape snapshots, exports both previews and records hashes for the input and output. All processing is local.

| Task | Requirements |
| --- | --- |
| Check VSDX package structure and page references | Python 3.10+, standard library |
| Rebuild a simple single-page VSDX as legacy VDX XML | Python 3.10+, standard library |
| Save VSD, VDX or VSDX as binary VSD or modern VSDX | Windows PowerShell 5.1 and desktop Visio |
| Rebuild before a native conversion | Both environments |

## Try it without Visio

Run these commands from the repository root to create a small bilingual drawing, check the file structure and export XML.

```sh
python examples/make_sample.py
python scripts/visio_checks.py sample.vsdx
python scripts/visio_rebuild_vdx.py sample.vsdx sample.vdx
```

The checker accepts multiple paths. XML checks compare shape IDs, text and geometry section counts. Binary VSD output requires desktop Visio.

## Native conversion

Open Visio with no documents and dismiss startup dialogs. Use Windows PowerShell 5.1 (`powershell.exe`). Only process trusted local drawings. Leave Visio alone until the job finishes.

```powershell
.\scripts\export_visio.ps1 -Source .\drawing.vsdx -OutputDir .\out\legacy -Format vsd
.\scripts\export_visio.ps1 -Source .\old.vsd -OutputDir .\out\modern -Format vsdx

$files = (Get-ChildItem -LiteralPath .\input -File -Filter '*.vsdx').FullName
.\scripts\export_visio.ps1 -Source $files -OutputDir .\out\batch -Format vsd
```

Use a fresh destination and distinct input basenames. After all checks pass, converted drawings appear at the top level. Review `_check` for per-page PNG pairs and a JSON report. Files left in staging after an error are unverified.

The native check compares page names and dimensions, group hierarchy, shape types, text, positions, sizes, angles and exact PNG file hashes. A rendering change can cause a strict comparison to fail. Test editing and saving on the target Visio version separately.

## Optional XML rebuild

For simple generated vector files that Visio cannot open directly, try `-RebuildXml` with a VSDX input. Only explicit single-page geometry is supported, including lines, polygons, ellipses, groups and basic labels. Masters, inherited styles, complex curves, live connections and embedded objects are out of scope. Unsupported input may be rejected or lose properties.

The native comparison starts at the rebuilt VDX. Compare the result with the original reference separately. For a batch of XML files only, use `-Format vdx`. The report will say `xml-only`. Set `-Python` to choose an interpreter.

## Tests

```sh
python -B -m unittest discover -s tests -v
```

Tests use synthetic files and include the offline wrapper if PowerShell is installed. Native checks run during a desktop conversion.
