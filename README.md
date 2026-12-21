## Usage

1. Download the latest [release](https://github.com/therepos/excelUI/releases/excelUI/latest/download/excelUI.zip).
2. Unzip it and double-click `excelUIsetup.cmd`, then press `1` to install (or update). Press `2` to remove.
3. The add-in is placed in `%APPDATA%\Microsoft\AddIns` and loads when Excel starts.

The installer is one script, `scripts/setup.ps1`, shared by excelUI, excelEY and wordUI. Each release packs it into `<name>setup.cmd`.

## Updating the add-in

Edit the `.bas` / `.cls` / `.xml` files in `src/excelUI` and push to `main`. CI rebuilds `excelUI.xlam` from source
(`scripts/vbabuild.py`, no Excel needed), commits it back and publishes a release. Don't edit the `.xlam` directly.

## Compile check

On a Windows PC with Excel, paste this into PowerShell to compile every module of `main` in Excel without building anything by hand:

```powershell
irm https://raw.githubusercontent.com/therepos/excelUI/main/scripts/compile-check.ps1 | iex
```

It prints `PASS`, or the file and line of the compile error. To check a branch before merging it, or one product: `& ([scriptblock]::Create((irm <same URL>))) -Branch my-branch -Product excelEY`. Nothing is saved or installed. Excel needs "Trust access to the VBA project object model" turned on once (File > Options > Trust Center > Trust Center Settings > Macro Settings).

## Structure

```
excelUI
├── .github
│   └── workflows
├── .scraps
├── app                 # Executables
├── docs                # Documentation
├── scripts             
│   └── docgen-bas.py   # Autogenerate doc/bas.md
├── src
│   └── bas             # Documentation
└── tmp                 # Temporary files
```

## Resources

- [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor)
- [ImageMSO Gallery](https://bert-toolkit.com/imagemso-list.html)

