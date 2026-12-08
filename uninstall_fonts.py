"""Uninstall fonts that install_fonts.py installed for the current user.

Only touches per-user fonts whose file name matches a font in the collection folder, and
(by default) only those installed today. Lists what it found and asks before removing.
"""
import argparse
import ctypes
import os
import platform
import time
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from install_fonts import (FONTS_REG_KEY, clear_progress, iter_fonts, notify_font_change,
                           show_progress, user_fonts_dir)


def collection_sources(fonts_dir):
    """Lowercased font file name -> where it comes from in the collection (zip name or loose)."""
    sources = {}
    for name, source, _ in iter_fonts(fonts_dir, []):
        sources.setdefault(name.lower(), source)
    return sources


def registry_values_by_file():
    """Lowercased font file name -> HKCU registry value names pointing at it."""
    import winreg

    by_file = defaultdict(list)
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, FONTS_REG_KEY) as key:
            for i in range(winreg.QueryInfoKey(key)[1]):
                value_name, data, _ = winreg.EnumValue(key, i)
                by_file[Path(str(data)).name.lower()].append(value_name)
    except FileNotFoundError:
        pass
    return by_file


def parse_when(text):
    """Local date or date+time: YYYY-MM-DD or 'YYYY-MM-DD HH:MM'."""
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        raise argparse.ArgumentTypeError(f"invalid date '{text}' (use YYYY-MM-DD or 'YYYY-MM-DD HH:MM')")


def describe_window(since, before):
    if since and before:
        return f'between {since:%Y-%m-%d %H:%M} and {before:%Y-%m-%d %H:%M}'
    if since:
        return f'since {since:%Y-%m-%d %H:%M}'
    if before:
        return f'before {before:%Y-%m-%d %H:%M}'
    return 'at any time'


def find_candidates(sources, since, before):
    """Per-user font files from the collection, written in [since, before) (None = unbounded)."""
    if since is None and before is None:
        in_window = lambda mtime: True
    else:
        start = since.timestamp() if since else float('-inf')
        # Files dated in the future (some zips carry bogus timestamps) weren't installed by us,
        # so an open-ended window stops at "now" rather than at infinity
        end = before.timestamp() if before else time.time() + 60
        in_window = lambda mtime: start <= mtime < end

    found = []
    for entry in os.scandir(user_fonts_dir()):
        if entry.is_file() and entry.name.lower() in sources and in_window(entry.stat().st_mtime):
            found.append(Path(entry.path))
    return sorted(found, key=lambda p: p.name.lower())


def uninstall_font(path, reg_value_names):
    import winreg

    # AddFontResourceW is reference-counted, so unload until Windows says it's gone
    for _ in range(10):
        if not ctypes.windll.gdi32.RemoveFontResourceW(str(path)):
            break
    if reg_value_names:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, FONTS_REG_KEY, 0, winreg.KEY_SET_VALUE) as key:
            for value_name in reg_value_names:
                winreg.DeleteValue(key, value_name)
    try:
        path.unlink()
    except PermissionError:
        # Registry entry is already gone, so a rerun after closing apps will still find the file
        raise PermissionError('file in use by a running app; close apps (or sign out) and run again')


def print_digest(removed, failed, sources, dry_run):
    line = '=' * 50
    print(f'\n{line}')
    print('FONT UNINSTALL SUMMARY' + (' (DRY RUN)' if dry_run else ''))
    print(line)

    by_source = defaultdict(list)
    for path in removed:
        by_source[sources[path.name.lower()]].append(path.name)
    print(f"\n[-] {'Would remove' if dry_run else 'Removed'} ({len(removed)}):")
    for source in sorted(by_source):
        print(f'  {source}')
        for name in sorted(by_source[source], key=str.lower):
            print(f'    - {name}')
    if not removed:
        print('    (none)')

    if failed:
        print(f'\n[!] Failed ({len(failed)}):')
        for path, reason in failed:
            print(f'    ! {path.name}: {reason}')
    print(line)


def confirm(prompt):
    try:
        return input(prompt).strip().lower() in ('y', 'yes')
    except EOFError:  # no interactive input available
        return False


def main():
    parser = argparse.ArgumentParser(description='Uninstall per-user fonts installed by install_fonts.py.')
    parser.add_argument('--dir', type=Path, default=Path(__file__).resolve().parent / 'fonts',
                        help='collection folder; only fonts found here are removed (default: ./fonts next to this script)')
    parser.add_argument('--since', type=parse_when, metavar='WHEN',
                        help="installed on or after WHEN: YYYY-MM-DD or 'YYYY-MM-DD HH:MM' "
                             '(default, if no --before: today)')
    parser.add_argument('--before', type=parse_when, metavar='WHEN',
                        help='installed before WHEN (a bare date means before that day starts)')
    parser.add_argument('--all', action='store_true', help='remove matching fonts regardless of install date')
    parser.add_argument('--dry-run', action='store_true', help='list what would be removed without removing')
    parser.add_argument('-y', '--yes', action='store_true', help="don't ask for confirmation")
    args = parser.parse_args()

    if args.all and (args.since or args.before):
        parser.error('--all cannot be combined with --since/--before')
    if args.since and args.before and args.since >= args.before:
        parser.error('--since must be earlier than --before')
    if not (args.all or args.since or args.before):
        args.since = datetime.combine(date.today(), datetime.min.time())

    if platform.system() != 'Windows':
        print(f'Only Windows is supported (detected {platform.system()}).')
        return
    if not args.dir.is_dir():
        print(f"Directory '{args.dir}' does not exist.")
        return

    sources = collection_sources(args.dir)
    candidates = find_candidates(sources, args.since, args.before)
    when_label = describe_window(args.since, args.before)

    if not candidates:
        print(f'No fonts from {args.dir.name}/ installed {when_label} were found.')
        return

    if args.dry_run:
        print_digest(candidates, [], sources, dry_run=True)
        return

    counts = defaultdict(int)
    for path in candidates:
        counts[sources[path.name.lower()]] += 1
    print(f'Found {len(candidates)} font(s) from {args.dir.name}/ installed {when_label}:')
    for source in sorted(counts):
        print(f'  {counts[source]:>5}  {source}')
    if not (args.yes or confirm('Remove them? [y/N] ')):
        print('Nothing removed.')
        return

    reg_values = registry_values_by_file()
    removed, failed = [], []
    try:
        for n, path in enumerate(candidates, 1):
            show_progress(f'[{n}/{len(candidates)}] {path.name}')
            try:
                uninstall_font(path, reg_values.get(path.name.lower(), []))
                removed.append(path)
            except Exception as e:
                failed.append((path, str(e)))
    except KeyboardInterrupt:
        clear_progress()
        print('Interrupted. Fonts removed so far stay removed; run again to continue.')
    clear_progress()

    if removed:
        notify_font_change()
    print_digest(removed, failed, sources, dry_run=False)


if __name__ == '__main__':
    main()
