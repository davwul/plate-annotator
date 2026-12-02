# Plate Annotator

Annotate 96-well plates with up to three conditions (for example *Sample*, *Antigen concentration* and *Serum dilution*), see each condition in unique colours and plates for a visual overview. Export everything to a ready-to-go formatted Excel file to print out for the lab.

The app runs in your web browser!

![Plate Annotator](docs/screenshot.png)

---

## Start here (no Python or coding needed)

1. **Download** the launcher for your computer:
   - **Windows:** [PlateAnnotator-Windows.zip](https://github.com/davwul/plate-annotator/releases/latest/download/PlateAnnotator-Windows.zip)
   - **Mac:** [PlateAnnotator-Mac.zip](https://github.com/davwul/plate-annotator/releases/latest/download/PlateAnnotator-Mac.zip)
2. **Unzip** it and put the launcher somewhere handy, for example on your Desktop.
3. **Double-click** it:
   - **Windows:** `Plate Annotator.bat`
   - **Mac:** `Plate Annotator.command`
4. The first start sets everything up (about a minute, needs internet). Then the app opens in your browser.

**Keep the black window open while you use the app.** Closing it stops the app.

### Mac: the first time only

macOS blocks files downloaded from the internet the first time you open them. To allow it:

- **Right-click** (or Ctrl+click) `Plate Annotator.command` → **Open** → **Open**.
- If you only see "Move to Bin" or "Done": open **System Settings → Privacy & Security**, scroll down and click **Open Anyway** next to *Plate Annotator.command*, then double-click the file again.

After that, a normal double-click works.

### Windows: if a blue "Windows protected your PC" box appears

Click **More info** → **Run anyway**. This only happens the first time.

### Updates

Automatic. Each time you start the app, it checks for the latest version. Without internet, it starts the version you already have.

### Saving your work

The app does **not** save automatically. Use **File → Export to Excel** (Alt+S) before you close the window. The file goes to your Downloads folder.

---

## Using the app

Open **Help → Shortcuts & mouse controls** in the app for the full list. The basics:

| Do this | To |
|---|---|
| Click a condition card on the left | Open it and show it on the plate |
| Type a condition name, then **Add value** | Create values (Enter adds the next one; `5+5` becomes `10`) |
| Click a value, then click or drag over wells | Paint that value onto the plate |
| Click a row letter or column number | Paint the whole row or column |
| Shift + drag | Paint a box |
| Right-click or Alt + click | Erase wells |
| Alt + Z / Shift + Alt + Z | Undo / redo (Edit → Undo History shows every step) |
| File → New plate / Duplicate Plate | Work on several plates in tabs |
| File → Export to Excel | Download one Excel file with all plates |

### The Excel file

- **List:** one row per well (Plate, Position, Condition 1, 2, 3).
- **Plates Combined:** each plate with all conditions written in the wells.
- **Plates Split:** one coloured plate per condition, with a colour legend.

---

## For people comfortable with a terminal

Install [uv](https://docs.astral.sh/uv/getting-started/installation/) once, then:

```
uv tool install "plate-annotator @ https://github.com/davwul/plate-annotator/archive/refs/heads/main.zip"
plate-annotator
```

To update, run the install command again with `--reinstall-package plate-annotator --refresh-package plate-annotator` added.

If you have git installed, this also works, and `uv tool upgrade plate-annotator` updates it:

```
uv tool install git+https://github.com/davwul/plate-annotator
```

Requires Python 3.11 or newer. uv downloads a suitable Python automatically if needed.

---

## For the maintainer

**Run from the repository folder** (uses a local, isolated environment):

```
uv run plate-annotator
```

**Important:** the launchers always fetch the latest code on the `main` branch. Anything you push to `main` reaches everyone the next time they start the app. Do unfinished work on a separate branch, and merge it into `main` when it's ready.

**Release a new version:**

1. Update `version` in `pyproject.toml` (the Help and Edit menus show it).
2. Commit and push to `main`.
3. Tag it, which also builds the launcher downloads:
   ```
   git tag v1.1.0
   git push --tags
   ```
   The **Release** workflow attaches `PlateAnnotator-Windows.zip` and `PlateAnnotator-Mac.zip` to a new GitHub Release. The download links at the top of this README always point to the newest release.

**Repository layout:**

```
src/plate_annotator/app.py     the app
src/plate_annotator/fonts/     Commit Mono font files (shipped with the app)
launchers/                     double-click launchers for Windows and Mac
.github/workflows/release.yml  builds the launcher downloads for each version tag
```

## Credits

- Built with [NiceGUI](https://nicegui.io) and [openpyxl](https://openpyxl.readthedocs.io).
- Colours: the Okabe–Ito colour-blind-friendly palette.
- Font: [Commit Mono](https://commitmono.com) by Eigil Nikolajsen, SIL Open Font License 1.1.
