# freeWordTools

A **Word VSTO add-in** (Ribbon) for batch pre-processing of Word documents:

- Accept all revisions (`AcceptAllRevisions`)
- Convert automatic numbering to plain text (`NumbersToText`)
- Unhide hidden text (`UnhideContent`)
- Change author / commenter (`ModifyMetaData`)

**Chinese:** [README.md](README.md)

## Ribbon

After Word starts, a **freeWordTools** tab appears with 4 button groups:

| Group | Buttons | Action |
|---|---|---|
| AcceptAllRevisions | `selectFilesAAR` / `openedFilesAAR` / `currentFileAAR` | Accept all revisions (selected files / opened documents / current document) |
| NumbersToText | `selectFilesNTT` / `openedFilesNTT` / `currentFileNTT` | Convert list numbering to text |
| UnhideContent | `selectFilesUHC` / `openedFilesUHC` / `currentFileUHC` | Unhide hidden text (body, headers/footers, text boxes) |
| ModifyMetaData | `selectFilesMMD` / `openedFilesMMD` / `currentFileMMD` | Change document author and commenter |

## Requirements

- Windows + desktop Microsoft Word (a VSTO-capable version)
- .NET Framework 4.8
- VSTO 4.0 runtime

## Install / run

This is a VSTO Word add-in (not a standalone exe):

1. Open `freeWordTools.sln` in Visual Studio (requires the "Office/SharePoint development" workload);
2. Build / Publish (ClickOnce `.vsto`), install the generated installer;
3. Start Word — the **freeWordTools** tab appears on the ribbon.

## Repository layout

| Path | Description |
|---|---|
| `freeWordTools.sln`, `freeWordTools.csproj` | Solution / project |
| `ThisAddIn.*` | VSTO add-in entry (Startup / Shutdown) |
| `freeWordTools.*` | Ribbon + 12 button handlers |
| `inputMetaData.*` | "Author / Commenter" input dialog |
| `Properties/` | Assembly info, resources, settings |
| `docs/USAGE.zh-CN.md` | Usage guide (Chinese) |
| `docs/CODE_NOTES.zh-CN.md` | Code notes (Chinese) |

## License

[MIT](LICENSE)
