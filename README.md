# fonts

A collection of fonts plus a script that installs them on Windows.

## Layout

- `fonts/`: font files (`.ttf` / `.otf`) and zips containing them
- `install_fonts.py`: installs everything in `fonts/` for the current user
- `uninstall_fonts.py`: removes fonts installed from `fonts/`, by install date

## Usage

Requires Python 3.8+ on Windows. No admin rights or extra packages needed.

```sh
python install_fonts.py --dry-run   # preview what would be installed
python install_fonts.py             # install
```

| Option | Description |
| --- | --- |
| `--dry-run` | Show what would be installed without changing anything |
| `-v`, `--verbose` | Print a line for every font, including skipped ones |
| `--dir PATH` | Font folder to use (default: `fonts/` next to the script) |

## What it does

- Picks up loose `.ttf`/`.otf` files and fonts inside zips at any folder depth, read directly from the zip with no temporary extraction. It ignores macOS `__MACOSX` junk.
- Installs per user into `%LOCALAPPDATA%\Microsoft\Windows\Fonts` and adds a registry entry under `HKCU`, so fonts survive a reboot.
- Skips fonts that are already installed (system-wide or per user), and fonts whose file name already appeared in another zip.
- A corrupt zip or a bad font is reported as a failure and doesn't stop the run.
- Ends with a summary:

```
==================================================
FONT INSTALL SUMMARY
==================================================

[+] Newly installed (3):
  Montserrat.zip
    + Montserrat-Bold.ttf
    + Montserrat-Regular.ttf
  (loose file)
    + VarelaRound-Regular.ttf

[!] Failed (1):
    ! broken.ttf in example.zip: Windows rejected the file (not a valid font?)

[=] Skipped (already installed or duplicate): 214
==================================================
```

While it runs, a single progress line updates in place. Ctrl+C stops it cleanly: fonts already installed are kept, the summary is still printed, and running it again carries on where it stopped.

## Uninstalling

`uninstall_fonts.py` removes per-user fonts whose file names match a font in `fonts/`. By default it only touches fonts installed today. It lists what it found and asks before removing anything.

```sh
python uninstall_fonts.py --dry-run             # list what would be removed
python uninstall_fonts.py                       # fonts installed today
python uninstall_fonts.py --since 2026-12-01    # installed on or after a date
python uninstall_fonts.py --before 2026-12-01   # installed before a date
python uninstall_fonts.py --since "2026-12-08 15:20" --before "2026-12-08 15:30"   # one run
python uninstall_fonts.py --all                 # any install date
```

| Option | Description |
| --- | --- |
| `--since WHEN` | Remove fonts installed on or after `WHEN` (default, if `--before` isn't given: today) |
| `--before WHEN` | Remove fonts installed before `WHEN`. A bare date means before that day starts. |
| `--all` | Ignore the install date (can't be combined with `--since`/`--before`) |

`WHEN` is `YYYY-MM-DD` or `"YYYY-MM-DD HH:MM"` in local time. The install time is the font file's modified time, and `--dry-run` shows exactly what a window matches.
| `--dry-run` | List what would be removed without removing |
| `-y`, `--yes` | Skip the confirmation prompt |
| `--dir PATH` | Collection folder to match against (default: `fonts/`) |

A font that a running app is using can't be deleted. Close the app, or sign out and back in, then run the script again. To remove a single font by hand, use Settings → Personalization → Fonts.