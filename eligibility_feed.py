"""Court-order eligibility feed shared by the dashboard and the commissioner app.

The ChatGPT dot commits assets/ncaa-eligibility.json to the GitHub repo. This
module fetches it, falls back to the last good copy (or the local checkout)
when GitHub is unreachable, and matches its players to the pool's player list.
"""
import json
import re
import threading
import time
import unicodedata
import urllib.request
from pathlib import Path

FEED_URL = (
    "https://raw.githubusercontent.com/averson-py/2027-MMPlayerPool/main/"
    "assets/ncaa-eligibility.json"
)
LOCAL_PATH = Path(__file__).parent / "assets" / "ncaa-eligibility.json"

# Any other feed status (for example "unknown") means no court-order information.
STATUS_MAP = {
    "eligible_under_court_order": "Eligible",
    "ineligible": "Ineligible",
}
NAME_SUFFIXES = {"jr", "sr", "ii", "iii", "iv", "v"}

_cache = {"feed": None, "fetched": 0.0, "failed": 0.0}
_lock = threading.Lock()
RETRY_AFTER_FAILURE = 60


def name_key(text):
    text = unicodedata.normalize("NFKD", str(text or ""))
    text = "".join(c for c in text if not unicodedata.combining(c))
    words = []

    for word in re.sub(r"[^a-z0-9 ]", " ", text.casefold()).split():
        if word not in NAME_SUFFIXES:
            words.append(word)

    return " ".join(words)


def team_key(text):
    return re.sub(r"[^a-z0-9]", "", str(text or "").casefold().replace("saint", "st"))


def parse_feed(data):
    """Return (as_of, [(player, school, 'Eligible'|'Ineligible'|None)]) from the feed JSON."""
    players = data.get("players") if isinstance(data, dict) else data

    if not isinstance(players, list):
        raise ValueError('Expected a "players" list.')

    entries = []

    for item in players:
        if not isinstance(item, dict):
            continue

        name = item.get("player_name") or item.get("player")
        status = str(item.get("eligibility_status") or item.get("status") or "")

        if name:
            entries.append((
                str(name),
                str(item.get("school") or item.get("team") or ""),
                STATUS_MAP.get(status.strip().casefold()),
            ))

    as_of = str(data.get("as_of") or "") if isinstance(data, dict) else ""
    return as_of, entries


def _load(text, source):
    as_of, entries = parse_feed(json.loads(text))
    return {"as_of": as_of, "entries": entries, "source": source, "stale": False}


def get_feed(max_age=300, force=False, timeout=10):
    """Return {'as_of', 'entries', 'source', 'stale'}, or None if no copy is available.

    Fetches from GitHub at most every `max_age` seconds (and waits a minute
    before retrying after a failure unless forced). If GitHub can't be reached,
    the last good copy is returned (marked stale), then the local checkout.
    """
    with _lock:
        cached = _cache["feed"]

        if cached and not force and time.time() - _cache["fetched"] < max_age:
            return cached

        if force or time.time() - _cache["failed"] >= RETRY_AFTER_FAILURE:
            try:
                request = urllib.request.Request(
                    FEED_URL, headers={"User-Agent": "Mozilla/5.0"}
                )

                with urllib.request.urlopen(request, timeout=timeout) as response:
                    feed = _load(response.read().decode("utf-8"), "github")

                _cache["feed"], _cache["fetched"] = feed, time.time()
                return feed
            except Exception:
                _cache["failed"] = time.time()

        if cached:
            return {**cached, "stale": True}

        try:
            feed = _load(LOCAL_PATH.read_text(encoding="utf-8"), "local file")
            feed["stale"] = True
            return feed
        except Exception:
            return None


def resolve_statuses(entries, players):
    """Match feed entries to `players`, a list of (id, name, team).

    Names must match; the school only breaks ties between players who share a
    name. Returns ({id: 'Eligible'|'Ineligible'}, [names not found in players]).
    """
    by_name = {}

    for player_id, name, team in players:
        key = name_key(name)

        if key:
            by_name.setdefault(key, []).append((player_id, team))

    statuses = {}
    ignored = []

    for name, school, status in entries:
        candidates = by_name.get(name_key(name), [])

        if len(candidates) > 1:
            school_key = team_key(school)
            candidates = [
                (player_id, team) for player_id, team in candidates
                if school_key and team_key(team) and (
                    team_key(team) == school_key
                    or team_key(team) in school_key
                    or school_key in team_key(team)
                )
            ]

        if len(candidates) != 1:
            ignored.append(name)
        elif status:
            statuses[candidates[0][0]] = status

    return statuses, ignored
