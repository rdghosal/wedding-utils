# wedding-utils

Scripts for wedding planning chores. Add new ones as needed.

## Setup

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env  # fill in secrets
```

## Utilities

### `export_playlist.py` — Spotify playlist → Excel

Pulls tracks from a Spotify playlist into a `.xlsx` with columns: `Singer - Song Name`, `Spotify Link`, `Length`. Length is a real Excel duration (`[mm]:ss`), so `SUM` works for time-budgeting (ceremony, cocktail hour, reception).

**One-time Spotify dev app setup** (free):

1. https://developer.spotify.com/dashboard → **Create app**.
2. Redirect URI: `http://127.0.0.1:8888/callback`. Check **Web API**.
3. Copy **Client ID** + **Client secret** into `.env`.
4. App starts in Development Mode — if you hit 403s, add your Spotify account under **User Management**.

**Run:**

```bash
python export_playlist.py "https://open.spotify.com/playlist/<id>"
# or: -o custom-name.xlsx
```

First run opens browser for OAuth; token cached in `.cache`.

## Adding a new utility

- Drop a `do_thing.py` at repo root.
- Add deps to `requirements.txt`.
- New secrets → add key to `.env.example` (placeholder) and `.env` (real value).
- Add a section here.
