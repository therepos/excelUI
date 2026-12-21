## Usage

Paste into PowerShell (no admin, Excel closed):

```powershell
irm https://github.com/therepos/excelUI/raw/main/scripts/setup.ps1 | iex
```

Pick `excelUI`, `excelEY` or `wordUI`, then Install, Update or Remove. The add-in is downloaded from its latest release into `%APPDATA%\Microsoft\AddIns` and set to load when Excel starts.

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

