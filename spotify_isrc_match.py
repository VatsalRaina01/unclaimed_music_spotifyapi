import os, re, argparse
from typing import List, Optional, Dict
from dataclasses import dataclass
from tqdm import tqdm

import pandas as pd
from pandas import DataFrame
from dotenv import load_dotenv
import spotipy
from spotipy.oauth2 import SpotifyClientCredentials

# ---------- Utilities ----------
ISRC_CLEAN_RE = re.compile(r'[^A-Z0-9]')

def normalize_isrc(x: Optional[str]) -> Optional[str]:
    if not isinstance(x, str) or not x.strip():
        return None
    x = x.upper().strip()
    x = ISRC_CLEAN_RE.sub('', x)
    return x or None

def find_isrc_column(df: DataFrame) -> Optional[str]:
    for c in df.columns:
        if 'isrc' in c.lower():
            return c
    return None

# ---------- Spotify Pull ----------
@dataclass
class TrackRow:
    track_name: str
    album_name: str
    album_type: str
    album_release_date: str
    disc_number: int
    track_number: int
    isrc: Optional[str]
    spotify_track_id: str
    spotify_album_id: str

def get_spotify_client() -> spotipy.Spotify:
    load_dotenv()
    cid = os.getenv("SPOTIFY_CLIENT_ID")
    secret = os.getenv("SPOTIFY_CLIENT_SECRET")
    if not cid or not secret:
        raise RuntimeError("Set SPOTIFY_CLIENT_ID and SPOTIFY_CLIENT_SECRET in .env")
    auth = SpotifyClientCredentials(client_id=cid, client_secret=secret)
    return spotipy.Spotify(
        auth_manager=auth,
        requests_timeout=20,
        retries=6,
        status_forcelist=(429, 500, 502, 503, 504),
    )

def search_artist_id(sp: spotipy.Spotify, artist_name: str) -> str:
    res = sp.search(q=f'artist:"{artist_name}"', type='artist', limit=1)
    items = res.get('artists', {}).get('items', [])
    if not items:
        raise ValueError(f"No artist found for {artist_name}")
    return items[0]['id']

def get_artist_albums(sp: spotipy.Spotify, artist_id: str, include_groups='album,single,compilation') -> Dict[str, dict]:
    albums = {}
    results = sp.artist_albums(artist_id, include_groups=include_groups, limit=50)
    while True:
        for a in results['items']:
            albums[a['id']] = a  # de-dupe by id
        if not results.get('next'):
            break
        results = sp.next(results)
    return albums

def get_album_tracks_all(sp: spotipy.Spotify, album_id: str) -> List[dict]:
    tracks = []
    results = sp.album_tracks(album_id, limit=50)
    while True:
        tracks.extend(results['items'])
        if not results.get('next'):
            break
        results = sp.next(results)
    return tracks

def chunked(iterable, n):
    buf = []
    for x in iterable:
        buf.append(x)
        if len(buf) == n:
            yield buf
            buf = []
    if buf:
        yield buf

def build_catalog(sp: spotipy.Spotify, artist_name: str) -> DataFrame:
    artist_id = search_artist_id(sp, artist_name)
    albums = get_artist_albums(sp, artist_id, include_groups='album,single,compilation')

    rows: List[TrackRow] = []
    for album_id, album in tqdm(albums.items(), desc="Albums"):
        album_name = album.get('name')
        album_type = album.get('album_type', '')
        album_release_date = album.get('release_date', '')

        tracks = get_album_tracks_all(sp, album_id)
        track_ids = [t['id'] for t in tracks if t.get('id')]

        for batch in chunked(track_ids, 50):
            full = sp.tracks(batch)['tracks']
            for ft in full:
                if ft is None:
                    continue
                ext = ft.get('external_ids') or {}
                isrc = normalize_isrc(ext.get('isrc'))
                rows.append(TrackRow(
                    track_name=ft.get('name', ''),
                    album_name=album_name,
                    album_type=album_type,
                    album_release_date=album_release_date,
                    disc_number=ft.get('disc_number', 0),
                    track_number=ft.get('track_number', 0),
                    isrc=isrc,
                    spotify_track_id=ft.get('id', ''),
                    spotify_album_id=album_id
                ))

    return pd.DataFrame([r.__dict__ for r in rows])

# ---------- TSV Cross-Reference (streaming) ----------
def stream_matches(tsv_path: str, artist_isrcs: set) -> DataFrame:
    # Probe first to discover ISRC column name
    head = pd.read_csv(tsv_path, sep='\t', dtype=str, nrows=200)
    isrc_col = find_isrc_column(head)
    if not isrc_col:
        raise ValueError("Couldn't find an ISRC column in the TSV.")
    matches = []
    chunks = pd.read_csv(tsv_path, sep='\t', dtype=str, chunksize=200_000)
    for chunk in tqdm(chunks, desc="Scanning TSV for matches"):
        chunk[isrc_col] = chunk[isrc_col].apply(normalize_isrc)
        sub = chunk[chunk[isrc_col].isin(artist_isrcs)]
        if not sub.empty:
            matches.append(sub)
    if matches:
        return pd.concat(matches, ignore_index=True)
    return pd.DataFrame(columns=head.columns)

# ---------- Excel Export ----------
def to_excel(out_path: str, catalog_df: DataFrame, matches_df: DataFrame, notes_text: Optional[str] = None):
    with pd.ExcelWriter(out_path, engine="xlsxwriter") as xw:
        # Sheet 1: Catalog
        cat_cols = ["track_name","album_name","album_type","album_release_date",
                    "disc_number","track_number","isrc","spotify_track_id","spotify_album_id"]
        catalog_df.to_excel(xw, sheet_name="Artist Catalog", index=False,
                            columns=[c for c in cat_cols if c in catalog_df.columns])
        # Sheet 2: Matches
        matches_df.to_excel(xw, sheet_name="Matches", index=False)
        # Sheet 3: Notes (optional)
        if notes_text:
            pd.DataFrame({"Notes":[notes_text]}).to_excel(xw, sheet_name="Notes", index=False)

        # Basic formatting: freeze header rows, set widths
        for sheet in ["Artist Catalog","Matches","Notes"]:
            if sheet in xw.sheets:
                ws = xw.sheets[sheet]
                ws.freeze_panes(1, 0)
                ws.set_column(0, 0, 28)
                ws.set_column(1, 8, 20)

# ---------- CLI ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--artist", required=True, help='Artist name, e.g. "Taylor Swift"')
    ap.add_argument("--tsv", required=True, help="Path to unclaimedmusicalworkrightshares.tsv")
    ap.add_argument("--out", default="results.xlsx", help="Output Excel path")
    ap.add_argument("--notes", default="", help="Notes to include on the Notes sheet")
    args = ap.parse_args()

    sp = get_spotify_client()
    catalog = build_catalog(sp, args.artist)

    # Normalize ISRCs and build set
    catalog["isrc_norm"] = catalog["isrc"].apply(normalize_isrc)
    isrcs = set(catalog["isrc_norm"].dropna())

    matches = stream_matches(args.tsv, isrcs)

    # Compose default notes if not provided
    notes = args.notes or (
        "Assumptions:\n"
        "- Included album,single,compilation (not 'appears_on').\n"
        "- ISRCs normalized to uppercase and stripped of non-alphanumerics.\n"
        f"Counts: catalog rows={len(catalog)}, unique ISRCs={len(isrcs)}, matches={len(matches)}."
    )

    to_excel(args.out, catalog, matches, notes_text=notes)
    print(f"Done. Wrote: {args.out}")

if __name__ == "__main__":
    main()
