import argparse
import ctypes
import os
import platform
import sys
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from functools import partial
from pathlib import Path, PurePosixPath

FONT_EXTENSIONS = ('.ttf', '.otf')
LOOSE_SOURCE = '(loose file)'
STATUS_MARKS = {'installed': '[+]', 'skipped': '[=]', 'failed': '[!]'}
SHOW_PROGRESS = sys.stdout.isatty()  # no \r progress line when output is piped to a file
PROGRESS_WIDTH = 79

# Windows constants
HWND_BROADCAST = 0xFFFF
WM_FONTCHANGE = 0x001D
FONTS_REG_KEY = r'Software\Microsoft\Windows NT\CurrentVersion\Fonts'


@dataclass
class Result:
    font: str
    source: str   # zip name, or LOOSE_SOURCE
    status: str   # "installed" | "skipped" | "failed"
    reason: str = ''


def user_fonts_dir():
    return Path(os.environ['LOCALAPPDATA']) / 'Microsoft' / 'Windows' / 'Fonts'


def system_fonts_dir():
    return Path(os.environ['WINDIR']) / 'Fonts'


def installed_font_names():
    """Lowercased file names of every font already installed, system-wide or per-user.

    Per-user fonts count only if they have a registry entry: a file in the user Fonts folder
    without one is a half-finished install (e.g. interrupted), and gets reinstalled over.
    """
    import winreg

    names = {entry.name.lower() for entry in os.scandir(system_fonts_dir())}
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, FONTS_REG_KEY) as key:
            for i in range(winreg.QueryInfoKey(key)[1]):
                _, value, _ = winreg.EnumValue(key, i)
                names.add(Path(str(value)).name.lower())
    except FileNotFoundError:
        pass  # no per-user fonts registered yet
    return names


def show_progress(text):
    """Overwrite a single status line in place (interactive terminals only)."""
    if SHOW_PROGRESS:
        print('\r' + text[:PROGRESS_WIDTH].ljust(PROGRESS_WIDTH), end='', flush=True)


def clear_progress():
    if SHOW_PROGRESS:
        print('\r' + ' ' * PROGRESS_WIDTH + '\r', end='', flush=True)


def iter_fonts(fonts_dir, results):
    """Yield (font_name, source, read) for every loose font file and every font inside a zip.

    Fonts are read straight from the zip (no temp extraction), at any depth inside it.
    `read()` returns the font's bytes; it is lazy so skipped fonts are never decompressed, and
    for zip entries it must be called before advancing the generator (the zip closes after).
    Zips that can't be read are recorded as failures.
    """
    for path in sorted(fonts_dir.iterdir()):
        if not path.is_file():
            continue
        suffix = path.suffix.lower()
        if suffix in FONT_EXTENSIONS:
            yield path.name, LOOSE_SOURCE, path.read_bytes
        elif suffix == '.zip':
            try:
                with zipfile.ZipFile(path) as zf:
                    for entry in zf.infolist():
                        entry_path = PurePosixPath(entry.filename)
                        # Skip folders and macOS resource-fork junk (__MACOSX/, ._Foo.ttf)
                        if (entry.is_dir() or '__MACOSX' in entry_path.parts
                                or entry_path.name.startswith('._')):
                            continue
                        if entry_path.suffix.lower() in FONT_EXTENSIONS:
                            yield entry_path.name, path.name, partial(zf.read, entry)
            except (zipfile.BadZipFile, OSError) as e:
                results.append(Result(path.name, path.name, 'failed', f'unreadable zip: {e}'))


def register_font(font_path):
    """Load the font into the current session and add a per-user registry entry so it survives reboots."""
    import winreg

    if not ctypes.windll.gdi32.AddFontResourceW(str(font_path)):
        raise OSError('Windows rejected the file (not a valid font?)')
    kind = 'OpenType' if font_path.suffix.lower() == '.otf' else 'TrueType'
    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, FONTS_REG_KEY) as key:
            winreg.SetValueEx(key, f'{font_path.stem} ({kind})', 0, winreg.REG_SZ, str(font_path))
    except BaseException:  # includes Ctrl+C
        ctypes.windll.gdi32.RemoveFontResourceW(str(font_path))
        raise


def install_font(font_name, read, dest_dir):
    dest = dest_dir / font_name
    try:
        dest.write_bytes(read())
        register_font(dest)
    except BaseException:  # includes Ctrl+C, so an interrupt can't leave a half-installed file
        try:
            dest.unlink(missing_ok=True)
        except OSError:
            # File still locked (e.g. antivirus scan). Swallow this so the original error is
            # reported; the file has no registry entry, so the next run reinstalls over it.
            pass
        raise


def notify_font_change():
    # Post (not Send): sending waits on every top-level window in turn (~400 here, each slow
    # while it re-reads its font list), and Ctrl+C can't interrupt a blocking Windows call
    ctypes.windll.user32.PostMessageW(HWND_BROADCAST, WM_FONTCHANGE, 0, 0)


def install_fonts_from_directory(fonts_dir, dry_run=False, verbose=False):
    results = []

    if not fonts_dir.is_dir():
        print(f"Directory '{fonts_dir}' does not exist.")
        return results

    if platform.system() != 'Windows':
        print(f'Only Windows is supported (detected {platform.system()}). Nothing was installed.')
        return results

    dest_dir = user_fonts_dir()
    if not dry_run:
        dest_dir.mkdir(parents=True, exist_ok=True)

    def record(font_name, source, status, reason=''):
        results.append(Result(font_name, source, status, reason))
        # Per-font lines only in verbose mode (the digest lists them anyway); failures always print
        if verbose or status == 'failed':
            clear_progress()
            print(f'{STATUS_MARKS[status]} {font_name} in {source}' + (f': {reason}' if reason else ''))

    installed = installed_font_names()
    seen = {}  # lowercased font name -> source it was first found in
    new_count = 0
    try:
        for n, (font_name, source, read) in enumerate(iter_fonts(fonts_dir, results), 1):
            show_progress(f'[{n} checked, {new_count} new] {font_name} ({source})')
            key = font_name.lower()
            if key in seen:
                record(font_name, source, 'skipped', f'duplicate of {seen[key]}')
            elif key in installed:
                seen[key] = source
                record(font_name, source, 'skipped', 'already installed')
            else:
                seen[key] = source
                try:
                    if not dry_run:
                        install_font(font_name, read, dest_dir)
                    record(font_name, source, 'installed', 'dry run' if dry_run else '')
                    new_count += 1
                except Exception as e:
                    record(font_name, source, 'failed', str(e))
    except KeyboardInterrupt:
        clear_progress()
        print('Interrupted. Fonts installed so far are kept; run again to continue.')
    clear_progress()

    if not dry_run and any(r.status == 'installed' for r in results):
        notify_font_change()

    return results


def print_digest(results, dry_run=False):
    by_status = defaultdict(list)
    for r in results:
        by_status[r.status].append(r)

    line = '=' * 50
    print(f'\n{line}')
    print('FONT INSTALL SUMMARY' + (' (DRY RUN)' if dry_run else ''))
    print(line)

    installed = by_status['installed']
    label = 'Would install' if dry_run else 'Newly installed'
    print(f'\n[+] {label} ({len(installed)}):')
    by_source = defaultdict(list)
    for r in installed:
        by_source[r.source].append(r.font)
    for source in sorted(by_source):
        print(f'  {source}')
        for font in sorted(by_source[source], key=str.lower):
            print(f'    + {font}')
    if not installed:
        print('    (none)')

    failed = by_status['failed']
    if failed:
        print(f'\n[!] Failed ({len(failed)}):')
        for r in failed:
            print(f'    ! {r.font} in {r.source}: {r.reason}')

    print(f'\n[=] Skipped (already installed or duplicate): {len(by_status["skipped"])}')
    print(line)


def main():
    parser = argparse.ArgumentParser(description='Install .ttf/.otf fonts (loose or zipped) for the current Windows user.')
    parser.add_argument('--dir', type=Path, default=Path(__file__).resolve().parent / 'fonts',
                        help='folder containing font files and/or zips (default: ./fonts next to this script)')
    parser.add_argument('--dry-run', action='store_true', help='show what would be installed without installing')
    parser.add_argument('-v', '--verbose', action='store_true', help='also list skipped fonts as they are found')
    args = parser.parse_args()

    results = install_fonts_from_directory(args.dir, dry_run=args.dry_run, verbose=args.verbose)
    print_digest(results, dry_run=args.dry_run)


if __name__ == '__main__':
    main()
