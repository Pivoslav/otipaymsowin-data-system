# Otipaymsowin Data System

Local desktop workflow app for NCSA: referral inbox, participant queue, Word form editors, timestamped PDF export, and SharePoint-ready sync files.

## Share online (GitHub Pages)

Documentation and a **read-only browser demo** are published from the [`docs/`](docs/) folder.

### One-time setup

1. **Authenticate GitHub CLI** (once on this PC):

   ```powershell
   gh auth login
   ```

2. **Create the repository and push** (from this project root):

   ```powershell
   gh repo create otipaymsowin-data-system --public --source=. --remote=origin --description="Otipaymsowin Data System — NCSA Phase 1 referral workflow demo" --push
   ```

   Or create [Otipaymsowin Data System](https://github.com/new) manually on GitHub as `otipaymsowin-data-system`, then:

   ```bash
   git remote add origin https://github.com/YOUR-USERNAME/otipaymsowin-data-system.git
   git push -u origin main
   ```

3. **Enable GitHub Pages**:

   ```powershell
   gh api repos/{owner}/otipaymsowin-data-system/pages -f "source[branch]=main" -f "source[path]=/docs"
   ```

   Or in the repo: **Settings → Pages →** branch **main**, folder **`/docs`**.

4. After a minute or two, the site is live at:

   `https://YOUR-USERNAME.github.io/otipaymsowin-data-system/`

   Re-run `.\build_github_pages.ps1` whenever you update HTML docs or demo data, then commit and push `docs/`.

### What works on GitHub Pages vs desktop

| Feature | GitHub Pages | Desktop app |
|--------|--------------|-------------|
| Browse UI & forms | Read-only preview | Full |
| Save forms / PDF export | No | Yes (requires Word on Windows) |
| Open participant files | No | Yes |
| SharePoint sync CSVs | Documented | Generated locally |

## Run the desktop demo (Windows)

1. Double-click **`Run Otipaymsowin.exe`** (build with `BUILD.bat` if missing).
2. Browser opens to `http://127.0.0.1:8765/`.
3. PDF export requires **Microsoft Word** installed.

Dev mode: `python launcher.py` from this folder (after `pip install -r requirements.txt`).

## Build the Windows app

```powershell
.\BUILD.bat
```

Produces `Run Otipaymsowin.exe` and `Install Otipaymsowin.exe` in this folder.

## Reset demo data (packaged app)

If test edits overwrote Maria or other seed participants:

```powershell
.\reset_demo_data.ps1
```

## Key documents (source)

| File | Purpose |
|------|---------|
| `SHAREPOINT-INTEGRATION-GUIDE.html` | IT integration guide |
| `STATE-OF-THE-PROJECT.html` | Technical overview |
| `PHASE-1-IMPLEMENTATION-PLAN.html` | Full implementation plan |
| `Otipaymsowin-Data-System-DEMO.html` | Main UI (served by Flask locally) |

## License / use

Internal NCSA prototype — adjust sharing and licensing as your organization requires.
