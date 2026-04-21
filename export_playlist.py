"""Export a Spotify playlist to .xlsx with Singer-Song, Link, Length columns."""

import argparse
import re
import sys
from pathlib import Path

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
import spotipy
from spotipy.oauth2 import SpotifyOAuth

SCOPE = "playlist-read-private playlist-read-collaborative"
MS_PER_DAY = 1000 * 60 * 60 * 24


def parse_playlist_id(value: str) -> str:
    # Accept full URL, spotify: URI, or bare ID.
    m = re.search(r"playlist[/:]([A-Za-z0-9]+)", value)
    if m:
        return m.group(1)
    if re.fullmatch(r"[A-Za-z0-9]+", value):
        return value
    sys.exit(f"Could not parse playlist ID from: {value!r}")


def fetch_all_items(sp: spotipy.Spotify, playlist_id: str) -> list[dict]:
    # /playlists/{id}/tracks 403s on this account; embedded paging page works.
    # Spotify returns the paging object under 'items' (not 'tracks') here.
    playlist = sp.playlist(playlist_id)
    page = playlist.get("items") or playlist.get("tracks")
    if not isinstance(page, dict) or "items" not in page:
        sys.exit(f"Unexpected response shape: keys={list(playlist.keys())}")
    items: list[dict] = []
    while page:
        items.extend(page["items"])
        page = sp.next(page) if page.get("next") else None
    return items


def row_for(item: dict) -> tuple[str, str, float] | None:
    if item.get("is_local"):
        return None
    track = item.get("item") or item.get("track")
    if track is None or track.get("type") != "track":
        return None
    artists = ", ".join(a["name"] for a in track["artists"])
    singer_song = f"{artists} - {track['name']}"
    link = track["external_urls"].get("spotify", "")
    length_days = track["duration_ms"] / MS_PER_DAY
    return singer_song, link, length_days


def write_workbook(rows: list[tuple[str, str, float]], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Playlist"

    headers = ("Singer - Song Name", "Spotify Link", "Length")
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    link_font = Font(color="0563C1", underline="single")
    for singer_song, link, length_days in rows:
        ws.append((singer_song, link, length_days))
        link_cell = ws.cell(row=ws.max_row, column=2)
        link_cell.hyperlink = link
        link_cell.font = link_font

    # [mm]:ss = elapsed minutes, no rollover at 60 — safe for SUM.
    for cell in ws["C"][1:]:
        cell.number_format = "[mm]:ss"

    widths = {"A": 45, "B": 60, "C": 10}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"

    wb.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("playlist", help="Playlist URL, URI, or ID")
    parser.add_argument("-o", "--output", help="Output .xlsx path")
    args = parser.parse_args()

    load_dotenv()
    playlist_id = parse_playlist_id(args.playlist)

    sp = spotipy.Spotify(auth_manager=SpotifyOAuth(scope=SCOPE))
    playlist_meta = sp.playlist(playlist_id, fields="name")
    print(f"Fetching '{playlist_meta['name']}'...")

    raw_items = fetch_all_items(sp, playlist_id)
    rows: list[tuple[str, str, float]] = []
    skipped = 0
    for item in raw_items:
        row = row_for(item)
        if row is None:
            skipped += 1
            continue
        rows.append(row)

    output = Path(args.output) if args.output else Path(f"playlist-{playlist_id}.xlsx")
    write_workbook(rows, output)

    print(f"Wrote {len(rows)} tracks to {output}" + (f" ({skipped} skipped)" if skipped else ""))


if __name__ == "__main__":
    main()
