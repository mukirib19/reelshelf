import os
import re
import sys
import json
import shutil
import queue
import string
import threading
import datetime
import tempfile
import webbrowser
import subprocess
import urllib.error
import urllib.parse
import urllib.request
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:  # optional: needed only to show posters.  Install with:  pip install pillow
    from PIL import Image, ImageTk
    HAVE_PIL = True
except Exception:
    HAVE_PIL = False

# ==================== CONFIGURATION ====================
# Change these in the UI too.
# TESTING: the old key is used as the fallback below. When testing is done,
# replace it with "" and set the new key with:  setx OMDB_API_KEY "your_new_key"
DEFAULT_SOURCE_DIR = r"G:\New folder"
DEFAULT_TARGET_DIR = r"G:\SortedTest"
DEFAULT_API_KEY = os.environ.get("OMDB_API_KEY", "73187339")
# =======================================================

MOVIES_DIR = "Movies"
SERIES_DIR = "Series"
ANIMATION_DIR = "Animation"
LIB_NAME = "_library.json"
LIB_PREV = "_library.prev.json"
MANIFEST_NAME = "_last_run.json"
LIST_NAME = "_library_list.txt"
REPORT_NAME = "_sorter_report.txt"
POSTER_DIR = "_posters"
MAX_LINK_ALERTS = 20

BG, CARD, FIELD = "#1e1e24", "#2d2d34", "#3a3a43"

VIDEO_EXTS = (".mp4", ".mkv", ".avi", ".mov", ".wmv", ".m4v", ".mpg", ".mpeg",
              ".ts", ".m2ts", ".flv", ".webm", ".divx")

# Files we silently ignore (subtitles, artwork, info files, scripts...).
# Anything NOT in VIDEO_EXTS and NOT in this list is reported as an unsupported format.
IGNORED_EXTS = {
    ".srt", ".sub", ".idx", ".ass", ".ssa", ".vtt", ".nfo", ".txt", ".jpg", ".jpeg",
    ".png", ".gif", ".bmp", ".webp", ".url", ".ini", ".db", ".sfv", ".nzb", ".md5",
    ".exe", ".html", ".htm", ".xml", ".lnk", ".log", ".torrent", ".diz", ".sample",
    ".py", ".pyc", ".json",
}

ADULT_RATINGS = {"R", "NC-17", "TV-MA", "X", "18", "18+", "M"}
NO_RATING = {"", "N/A", "NOT RATED", "UNRATED", "NR"}

TV_PATTERNS = [
    re.compile(
        r"^(?P<title>.+?)[.\s_\-]+[sS](?P<s>\d{1,2})[eE](?P<e>\d{1,3})"
        r"(?P<more>(?:[-_]?[eE]\d{1,3})*)"
    ),
    re.compile(r"^(?P<title>.+?)[.\s_\-]+(?P<s>\d{1,2})x(?P<e>\d{2,3})(?!\d)"),
]
SEASON_WORD = re.compile(r"(?i)\bseasons?[\s._-]*(\d{1,2})\b")
SEASON_S = re.compile(r"(?:^|[.\s_\-])[sS](\d{1,2})(?![\deE])")
EP_PATTERNS = [
    re.compile(r"(?i)S\d{1,2}[\s._-]?E(\d{1,3})"),
    re.compile(r"(?i)\b(?:e|ep|episode)[\s._-]*(\d{1,3})\b"),
    re.compile(r"^\s*(\d{1,3})(?=[\s._-]|$)"),
]
QUALITY_TAGS = re.compile(
    r"\b(480p|576p|720p|1080p|2160p|4k|uhd|bluray|blu-ray|brrip|bdrip|webrip|"
    r"web-dl|webdl|hdtv|dvdrip|hdrip|x264|x265|h264|h265|hevc|xvid|remux)\b",
    re.IGNORECASE,
)

# PowerShell helper that creates many .lnk shortcuts in ONE process (fast, no admin needed).
LNK_SCRIPT = r"""param([string]$jsonPath)
$items = Get-Content -Raw -Encoding UTF8 -LiteralPath $jsonPath | ConvertFrom-Json
$shell = New-Object -ComObject WScript.Shell
foreach ($i in $items) {
    try {
        $s = $shell.CreateShortcut($i.link)
        $s.TargetPath = $i.target
        $s.Save()
    } catch {
        Write-Output ("FAIL`t" + $i.link)
    }
}
"""


# ====================================================================
#                      FILENAME PARSING HELPERS
# ====================================================================
def clean_title(raw):
    """'Breaking.Bad_(2008)' -> 'Breaking Bad',  'S.W.A.T.' -> 'SWAT'."""
    t = re.sub(r"(?<![A-Za-z])((?:[A-Za-z]\.){2,}[A-Za-z]?)(?![A-Za-z])",
               lambda m: m.group(1).replace(".", "") + " ", raw)
    t = re.sub(r"[._]+", " ", t)
    t = re.sub(r"[\(\[]\s*(?:19|20)\d{2}\s*[\)\]]", " ", t)
    t = re.sub(r"\s+", " ", t).strip(" -")
    return string.capwords(t)


def title_and_year(raw):
    """'S.W.A.T.2017' -> ('Swat', '2017')."""
    year = None
    m = re.search(r"[\(\[]\s*((?:19|20)\d{2})\s*[\)\]]", raw)
    if m:
        year = m.group(1)
    title = clean_title(raw)
    m2 = re.search(r"\s+((?:19|20)\d{2})$", title)
    if m2:
        year = year or m2.group(1)
        title = title[: m2.start()].strip()
    return title, year


def parse_tv(filename):
    """Returns (show, season, [episodes], year) from the FILENAME, or None."""
    base = os.path.splitext(filename)[0]
    for pattern in TV_PATTERNS:
        m = pattern.search(base)
        if m:
            show, year = title_and_year(m.group("title"))
            if not show:
                continue
            episodes = [int(m.group("e"))]
            more = m.groupdict().get("more") or ""
            episodes += [int(n) for n in re.findall(r"\d+", more)]
            return show, int(m.group("s")), episodes, year
    return None


def season_from_text(text):
    m = SEASON_WORD.search(text) or SEASON_S.search(text)
    if m:
        return int(m.group(1)), text[: m.start()]
    return None


def episode_from_filename(base):
    for p in EP_PATTERNS:
        m = p.search(base)
        if m:
            return int(m.group(1))
    return None


def parse_tv_from_path(parts, filename):
    """Fallback: season/show come from the folder names."""
    base = os.path.splitext(filename)[0]
    for i in range(len(parts) - 1, -1, -1):
        found = season_from_text(parts[i])
        if not found:
            continue
        season, before = found
        title, year = title_and_year(before)
        if not title and i > 0:
            title, year = title_and_year(parts[i - 1])
        ep = episode_from_filename(base)
        return title, season, ([ep] if ep is not None else []), year
    return None


def parse_movie(filename):
    """Returns (title, year_or_None) from 'Inception.2010.1080p.BluRay.x264.mkv'."""
    base = os.path.splitext(filename)[0]
    base = re.sub(r"[._]+", " ", base)
    m = re.search(r"^(.+)[\s(\[\-]+((?:19|20)\d{2})(?=[\s)\]\-]|$)", base)
    if m:
        return clean_title(m.group(1)), m.group(2)
    q = QUALITY_TAGS.search(base)
    title = base[: q.start()] if q else base
    return clean_title(title), None


# ====================================================================
#                          SMALL UTILITIES
# ====================================================================
def safe_folder_name(name):
    return re.sub(r'[<>:"/\\|?*]', "_", str(name)).strip(" .") or "Unknown"


def format_ranges(numbers):
    """[1,2,3,6,8,9] -> '1-3, 6, 8-9'"""
    nums = sorted(set(numbers))
    if not nums:
        return ""
    parts, start, prev = [], nums[0], nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
            continue
        parts.append(f"{start}-{prev}" if start != prev else str(start))
        start = prev = n
    parts.append(f"{start}-{prev}" if start != prev else str(start))
    return ", ".join(parts)


def inside_dir(path, folder):
    p = os.path.normcase(os.path.abspath(path))
    f = os.path.normcase(os.path.abspath(folder))
    return p == f or p.startswith(f + os.sep)


def na(value):
    return None if value in (None, "", "N/A") else value


def is_ok(data):
    return bool(data) and data.get("Response") == "True"


def year_matches(info, year):
    if not year:
        return True
    m = re.match(r"(\d{4})", str(info.get("Year", "")))
    if not m:
        return True
    return abs(int(m.group(1)) - int(year)) <= 1


def genres_of(info):
    if is_ok(info):
        genre = info.get("Genre", "N/A")
        if genre and genre != "N/A":
            found = [g.strip() for g in genre.split(",") if g.strip()]
            if found:
                return found
    return ["Unknown"]


def meta_from_omdb(d):
    return {
        "imdbID": d.get("imdbID"), "title": d.get("Title"), "year": na(d.get("Year")),
        "rated": na(d.get("Rated")), "imdb_rating": na(d.get("imdbRating")),
        "runtime": na(d.get("Runtime")), "genres": genres_of(d), "poster": na(d.get("Poster")),
        "plot": na(d.get("Plot")), "total_seasons": na(d.get("totalSeasons")),
        "kind": d.get("Type"), "season_eps": {},
    }


def fmt_runtime(rt):
    m = re.match(r"(\d+)\s*min", str(rt or ""))
    if not m:
        return ""
    h, mins = divmod(int(m.group(1)), 60)
    return f"{h}h {mins}m" if h else f"{mins}m"


def runtime_minutes(rt):
    m = re.match(r"(\d+)\s*min", str(rt or ""))
    return int(m.group(1)) if m else 0


def is_animation(meta):
    return "Animation" in (meta.get("genres") or [])


def audience_of(rated):
    r = str(rated or "").strip().upper()
    if r in ADULT_RATINGS:
        return "Adults"
    if r in NO_RATING:
        return "Unrated"
    return "General"


def animation_group(meta, by):
    """by = 'audience' (Adults/General/Unrated) or 'rating' (PG, TV-MA, ...)."""
    if by == "rating":
        r = str(meta.get("rated") or "").strip()
        return r if r and r.upper() not in NO_RATING else "Unrated"
    return audience_of(meta.get("rated"))


def destination_dirs(meta, kind, sub, tgt, anim_sep, anim_by):
    top = MOVIES_DIR if kind == "movie" else SERIES_DIR
    genres = meta.get("genres") or ["Unknown"]
    if anim_sep and is_animation(meta):
        group = safe_folder_name(animation_group(meta, anim_by))
        return [os.path.normpath(os.path.join(tgt, ANIMATION_DIR, group, top, sub))]
    return [os.path.normpath(os.path.join(tgt, top, safe_folder_name(g), sub)) for g in genres]


def open_path(path):
    if os.name == "nt":
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


# ====================================================================
#                          LIBRARY STORAGE
# ====================================================================
def new_library():
    return {"version": 1, "meta": {}, "files": {}, "lookups": {}}


def lib_path(tgt, name=LIB_NAME):
    return os.path.join(tgt, name)


def save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, indent=1, ensure_ascii=False)
    os.replace(tmp, path)


def load_library(tgt):
    try:
        with open(lib_path(tgt), "r", encoding="utf-8") as f:
            lib = json.load(f)
        for k in ("meta", "files", "lookups"):
            lib.setdefault(k, {})
        return lib
    except (OSError, ValueError):
        return None


# ---- rows for the UI and the .txt export
def make_row(kind, meta, entries):
    title = meta.get("title") or entries[0].get("show") or "?"
    try:
        imdb = float(meta.get("imdb_rating")) if meta.get("imdb_rating") else None
    except ValueError:
        imdb = None
    try:
        year_num = int(str(meta.get("year") or "")[:4])
    except ValueError:
        year_num = 0
    return {"kind": kind, "meta": meta, "entries": entries, "title": title, "imdb": imdb,
            "year_num": year_num}


def build_rows(lib):
    rows, series = [], {}
    for e in lib["files"].values():
        mk = e.get("meta_key")
        if e.get("kind") == "series":
            series.setdefault(mk, []).append(e)
        else:
            rows.append(make_row("movie", lib["meta"].get(mk, {}), [e]))
    for mk, es in series.items():
        rows.append(make_row("series", lib["meta"].get(mk, {}), es))
    return rows


def length_text(row):
    if row["kind"] == "movie":
        return fmt_runtime(row["meta"].get("runtime"))
    n = len(row["entries"])
    return f"{n} episode{'s' if n != 1 else ''}"


def category_text(row, anim_by):
    meta = row["meta"]
    return f"Animation · {animation_group(meta, anim_by)}" if is_animation(meta) else ""


def row_values(row, anim_by):
    m = row["meta"]
    return (row["title"], "Movie" if row["kind"] == "movie" else "Series", m.get("year") or "",
            m.get("rated") or "", m.get("imdb_rating") or "", length_text(row),
            ", ".join(m.get("genres") or []), category_text(row, anim_by))


def row_folder(row):
    dirs = [os.path.dirname(e["path"]) for e in row["entries"]]
    if len(dirs) == 1:
        return dirs[0]
    try:
        return os.path.commonpath(dirs)
    except ValueError:
        return dirs[0]


def detail_text(row, anim_by):
    m, lines = row["meta"], []
    year = f" ({m.get('year')})" if m.get("year") else ""
    lines.append(f"{row['title']}{year}")
    lines.append(f"Type: {'Movie' if row['kind'] == 'movie' else 'Series'}")
    lines.append(f"Rated: {m.get('rated') or '-'}    IMDb: {m.get('imdb_rating') or '-'}")
    if row["kind"] == "movie":
        lines.append(f"Duration: {fmt_runtime(m.get('runtime')) or '-'}")
    else:
        seasons = {}
        for e in row["entries"]:
            seasons[e.get("season")] = seasons.get(e.get("season"), 0) + 1
        lines.append(f"Episodes on disk: {len(row['entries'])}")
        for s in sorted(seasons, key=lambda x: (x is None, x)):
            aired = (m.get("season_eps") or {}).get(str(s))
            extra = f" of {len(aired)} aired" if aired else ""
            lines.append(f"   Season {s}: {seasons[s]}{extra}")
        if m.get("runtime"):
            lines.append(f"Episode length: ~{m['runtime']}")
    lines.append(f"Genres: {', '.join(m.get('genres') or [])}")
    cat = category_text(row, anim_by)
    if cat:
        lines.append(f"Category: {cat}")
    if m.get("plot"):
        lines.append("")
        lines.append(m["plot"])
    lines.append("")
    lines.append("Location:")
    lines.append(row["entries"][0]["path"] if row["kind"] == "movie" else row_folder(row))
    return "\n".join(lines)


def short(text, width):
    text = str(text)
    return text if len(text) <= width else text[: width - 2] + ".."


def row_key(row):
    """Stable identity for a row, used to jump to a title from the 'More like this' list."""
    e = row["entries"][0]
    return ("series", e["meta_key"]) if row["kind"] == "series" else ("movie", e["path"])


def similar_rows(row, rows, limit=8):
    """Titles from YOUR library that are alike: shared genres first, then rating, year, audience."""
    m = row["meta"]
    genres = set(m.get("genres") or []) - {"Unknown"}
    if not genres:
        return []
    me = row_key(row)
    scored = []
    for r in rows:
        if row_key(r) == me or (r["entries"][0]["meta_key"] == row["entries"][0]["meta_key"]
                                and r["kind"] == row["kind"]):
            continue
        other = set(r["meta"].get("genres") or []) - {"Unknown"}
        shared = genres & other
        if not shared:
            continue
        score = 3.0 * len(shared) / len(genres | other)
        if r["kind"] == row["kind"]:
            score += 0.5
        score += 0.5 if is_animation(r["meta"]) == is_animation(m) else -1.0
        if r["imdb"] is not None and row["imdb"] is not None:
            score += 0.5 * max(0.0, 1 - abs(r["imdb"] - row["imdb"]) / 3)
        if r["year_num"] and row["year_num"]:
            score += 0.3 * max(0.0, 1 - abs(r["year_num"] - row["year_num"]) / 20)
        if audience_of(r["meta"].get("rated")) == audience_of(m.get("rated")):
            score += 0.3
        scored.append((score, r["imdb"] or 0, r))
    scored.sort(key=lambda t: (-t[0], -t[1], t[2]["title"].lower()))
    return [t[2] for t in scored[:limit]]


def export_list_txt(rows, path, anim_by, only_genre=None):
    """Neat, genre-sorted list. A title with several genres appears under each of them."""
    W = 84
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    movies = [r for r in rows if r["kind"] == "movie"]
    series = [r for r in rows if r["kind"] == "series"]

    out = ["=" * W, "MEDIA LIBRARY LIST".center(W), f"Generated {now}".center(W)]
    if only_genre:
        out.append(f"Genre filter: {only_genre}".center(W))
    out += ["=" * W, "", f"  Total: {len(movies)} movie(s) and {len(series)} series", ""]

    head = f"  {'No.':>4}  {'Title':<34}  {'Year':<9}  {'Rated':<7}  {'IMDb':<5}  {'Length':<10}"
    rule = "  " + "-" * (len(head) - 2)

    def item_lines(i, r):
        m = r["meta"]
        year = str(m.get("year") or "-").replace("\u2013", "-")
        line = (f"  {i:>4}  {short(r['title'], 34):<34}  {year:<9}  {str(m.get('rated') or '-'):<7}  "
                f"{str(m.get('imdb_rating') or '-'):<5}  {(length_text(r) or '-'):<10}")
        extra = [g for g in (m.get("genres") or []) if g != current_genre]
        lines = [line]
        if extra:
            lines.append(f"{'':>8}Also in: {', '.join(extra)}")
        lines.append(f"{'':>8}Location: {r['entries'][0]['path'] if r['kind'] == 'movie' else row_folder(r)}")
        return lines

    current_genre = ""
    for label, kind, subset in (("MOVIES", "movie", movies), ("SERIES", "series", series)):
        by_genre = {}
        for r in subset:
            for g in (r["meta"].get("genres") or ["Unknown"]):
                if only_genre and g != only_genre:
                    continue
                by_genre.setdefault(g, []).append(r)
        shown = len(by_genre.get(only_genre, [])) if only_genre else len(subset)
        out += ["#" * W, f"  {label}  ({shown})", "#" * W]
        if not by_genre:
            out += ["  (none)", ""]
            continue
        order = sorted(by_genre, key=lambda g: (g == "Unknown", g.lower()))
        out.append("  Genres: " + ", ".join(f"{g} ({len(by_genre[g])})" for g in order))
        out.append("")
        for g in order:
            current_genre = g
            items = sorted(by_genre[g], key=lambda r: r["title"].lower())
            noun = ("movie" if len(items) == 1 else "movies") if kind == "movie" else "series"
            out += [f"  {g.upper()}  -  {len(items)} {noun}", head, rule]
            if g == "Animation":
                groups = {}
                for r in items:
                    groups.setdefault(animation_group(r["meta"], anim_by), []).append(r)
                n = 0
                for grp in sorted(groups):
                    out.append(f"  [ {grp} ]  ({len(groups[grp])})")
                    for r in groups[grp]:
                        n += 1
                        out += item_lines(n, r)
            else:
                for n, r in enumerate(items, 1):
                    out += item_lines(n, r)
            out.append("")
    out += ["=" * W, "End of list".center(W), "=" * W, ""]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))


# ====================================================================
#                      ENGINE (no UI code in here)
# ====================================================================
class Engine:
    def __init__(self, api_key, log, notify):
        self.api_key = api_key
        self._log = log
        self._notify = notify
        self.cache = {}
        self.abort_api = False
        self.symlinks_ok = True
        self.lnk_jobs = []
        self.issues = []
        self.lib = new_library()
        self.touched = set()
        self.manifest = {"links": [], "dirs": [], "moves": []}
        self.stats = {}
        self.mode = "catalog"
        self.anim_sep = True
        self.anim_by = "audience"

    def log(self, msg):
        self._log(msg)

    def notify(self, msg):
        self.issues.append(msg)
        self._notify(msg)

    # ----------------------------------------------------- OMDb client
    def omdb_get(self, **params):
        if self.abort_api:
            return None
        cache_key = tuple(sorted((k, str(v)) for k, v in params.items()))
        if cache_key in self.cache:
            return self.cache[cache_key]
        query = dict(params)
        query["apikey"] = self.api_key
        url = "https://www.omdbapi.com/?" + urllib.parse.urlencode(query)
        try:
            with urllib.request.urlopen(url, timeout=15) as r:
                data = json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code == 401:
                self.abort_api = True
                self.notify("OMDb rejected the API key or the daily limit is used up (HTTP 401). "
                            "Lookups stopped; remaining files were not catalogued.")
            else:
                self.log(f"❗ OMDb HTTP error {e.code}")
            return None
        except Exception as e:
            self.log(f"❗ Network/API error: {e}")
            return None
        if data.get("Response") != "True":
            err = str(data.get("Error", "")).lower()
            if "limit" in err or "invalid api key" in err:
                self.abort_api = True
                self.notify(f"OMDb error: {data.get('Error')}. Lookups stopped; remaining files were not catalogued.")
                return None
        self.cache[cache_key] = data
        return data

    def search_attempts(self, cand, year, kind):
        params = {"t": cand, "type": kind}
        if year and kind == "movie":
            params["y"] = year
        yield self.omdb_get(**params), False
        if "y" in params:
            yield self.omdb_get(t=cand, type=kind), False
        for y_try in ([year, None] if year else [None]):
            sp = {"s": cand, "type": kind}
            if y_try:
                sp["y"] = y_try
            res = self.omdb_get(**sp)
            if is_ok(res) and res.get("Search"):
                results = res["Search"]
                pick = results[0]
                if year:
                    for r in results:
                        if str(r.get("Year", "")).startswith(year):
                            pick = r
                            break
                yield self.omdb_get(i=pick["imdbID"]), True

    def lookup(self, title, year, kind, example_file):
        """Returns the library meta key for this title, or None if lookups were aborted."""
        lk = f"{kind}|{title.lower()}|{year or ''}"
        known = self.lib["lookups"].get(lk)
        if known and known in self.lib["meta"]:
            return known

        words = title.split()
        candidates = [title]
        if len(words) > 1:
            candidates.append(" ".join(words[:-1]))  # 'Riverdale Us' -> 'Riverdale'

        chosen = fallback = None
        for idx, cand in enumerate(candidates):
            for data, via_search in self.search_attempts(cand, year, kind):
                if self.abort_api:
                    return None
                if not is_ok(data):
                    continue
                fuzzy = via_search or idx > 0
                if year_matches(data, year):
                    chosen = (data, fuzzy)
                    break
                if fallback is None:
                    fallback = (data, fuzzy)
            if chosen:
                break
        if self.abort_api and chosen is None and fallback is None:
            return None

        if chosen:
            data, fuzzy = chosen
            if fuzzy:
                self.notify(f"Best-guess match: '{title}' was matched to '{data.get('Title')}' "
                            f"({data.get('Year')}). Please verify. File: {example_file}")
        elif fallback:
            data = fallback[0]
            self.notify(f"Year mismatch: '{title}' ({year}) was matched to '{data.get('Title')}' "
                        f"({data.get('Year')}). Please verify. File: {example_file}")
        else:
            data = None

        if data:
            mk = data["imdbID"]
            old = self.lib["meta"].get(mk, {})
            meta = meta_from_omdb(data)
            if old.get("season_eps"):
                meta["season_eps"] = old["season_eps"]
            self.lib["meta"][mk] = meta
        else:
            self.notify(f"No OMDb match for {kind} '{title}' (or the lookup failed). "
                        f"Filed under 'Unknown'. File: {example_file}")
            mk = f"unmatched:{kind}:{title.lower()}:{year or ''}"
            self.lib["meta"][mk] = {"imdbID": None, "title": title, "year": year, "rated": None,
                                    "imdb_rating": None, "runtime": None, "genres": ["Unknown"],
                                    "poster": None, "plot": None, "total_seasons": None,
                                    "kind": kind, "season_eps": {}}
        self.lib["lookups"][lk] = mk
        return mk

    # ------------------------------------------- folders / shortcuts / moves
    def ensure_dir(self, path):
        missing, p = [], path
        while p and not os.path.isdir(p):
            missing.append(p)
            parent = os.path.dirname(p)
            if parent == p:
                break
            p = parent
        if missing:
            os.makedirs(path, exist_ok=True)
            self.manifest["dirs"].extend(reversed(missing))

    def make_shortcut(self, source, destination):
        """Returns the shortcut path (existing or new), or None on failure."""
        for cand in (destination, destination + ".lnk"):
            if os.path.lexists(cand):
                return cand
        if self.symlinks_ok:
            try:
                os.symlink(source, destination)
                self.manifest["links"].append(destination)
                return destination
            except OSError as e:
                self.symlinks_ok = False
                self.log("⚠ Symlinks are blocked (Windows Developer Mode or Administrator needed). "
                         f"Using regular .lnk shortcut files instead. Details: {e}")
        if os.name != "nt":
            self.log(f"❗ Could not link {os.path.basename(source)} (no symlink permission).")
            return None
        self.lnk_jobs.append((destination + ".lnk", source))
        self.manifest["links"].append(destination + ".lnk")
        return destination + ".lnk"

    def create_lnk_batch(self):
        if not self.lnk_jobs:
            return
        self.log(f"Creating {len(self.lnk_jobs)} .lnk shortcut(s)...")
        data = [{"link": l, "target": t} for l, t in self.lnk_jobs]
        try:
            with tempfile.TemporaryDirectory() as tmp:
                json_path = os.path.join(tmp, "jobs.json")
                ps_path = os.path.join(tmp, "make_shortcuts.ps1")
                with open(json_path, "w", encoding="utf-8") as f:
                    json.dump(data, f)
                with open(ps_path, "w", encoding="ascii") as f:
                    f.write(LNK_SCRIPT)
                proc = subprocess.run(
                    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path, json_path],
                    capture_output=True, text=True, timeout=900,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            failed = [ln.split("\t", 1)[1] for ln in proc.stdout.splitlines() if ln.startswith("FAIL\t")]
            if proc.returncode != 0 and not failed:
                self.notify(f"Shortcut creation failed: {proc.stderr.strip()[:300] or 'PowerShell error'}")
            for path in failed[:MAX_LINK_ALERTS]:
                self.notify(f"Could not create shortcut: {path}")
            if len(failed) > MAX_LINK_ALERTS:
                self.notify(f"{len(failed) - MAX_LINK_ALERTS} more shortcut failures not listed individually.")
        except Exception as e:
            self.notify(f"Shortcut creation failed: {type(e).__name__}: {e}")

    def move_original(self, source, destination, display):
        if os.path.lexists(destination):
            self.notify(f"Not moved: a file named '{os.path.basename(destination)}' already exists at the "
                        f"destination ('{display}' stays where it was).")
            return None
        try:
            shutil.move(source, destination)
            return destination
        except (OSError, shutil.Error) as e:
            self.notify(f"Could not move '{display}': {e}")
            return None

    def place(self, entry, meta, kind, sub, tgt, file, source_path, display):
        folders = destination_dirs(meta, kind, sub, tgt, self.anim_sep, self.anim_by)
        for f in folders:
            self.ensure_dir(f)
        dests = [os.path.join(f, file) for f in folders]

        if self.mode == "move":
            moved = self.move_original(source_path, dests[0], display)
            if moved is None:
                self.stats["link_failed"] += 1
                return
            self.stats["moved"] += 1
            self.manifest["moves"].append([source_path, moved])
            self.lib["files"].pop(os.path.normcase(source_path), None)
            entry["path"] = moved
            self.lib["files"][os.path.normcase(moved)] = entry
            link_source, rest = moved, dests[1:]
        else:
            link_source, rest = source_path, dests

        for d in rest:
            link = self.make_shortcut(link_source, d)
            if link:
                entry["links"].append(link)
            else:
                self.stats["link_failed"] += 1
                if self.stats["link_failed"] <= MAX_LINK_ALERTS:
                    self.notify(f"Could not create a shortcut for '{display}' at {os.path.dirname(d)}.")

    # ----------------------------------------------------------- scanning
    def process_file(self, source_path, file, parts, tgt):
        display = os.path.join(*parts, file) if parts else file
        tv = parse_tv(file) or parse_tv_from_path(parts, file)
        if tv:
            show, season, episodes, year = tv
            if not show:
                self.notify(f"Not catalogued: could not work out the show name for '{display}'.")
                self.stats["skipped"] += 1
                return
            kind = "series"
            mk = self.lookup(show, year, "series", file)
        else:
            show, year = parse_movie(file)
            season, episodes, kind = None, [], "movie"
            mk = self.lookup(show, year, "movie", file)
        if mk is None:
            self.stats["not_sorted"] += 1
            return

        meta = self.lib["meta"][mk]
        entry = {"path": source_path, "orig_path": source_path, "kind": kind, "meta_key": mk,
                 "show": show, "season": season, "episodes": episodes, "links": [],
                 "added": datetime.date.today().isoformat()}
        self.lib["files"][os.path.normcase(source_path)] = entry
        self.stats["new"] += 1
        if kind == "series":
            self.touched.add(mk)
            self.stats["episodes"] += 1
            sub = os.path.join(safe_folder_name(meta.get("title") or show), f"Season {season:02d}")
        else:
            self.stats["movies"] += 1
            sub = ""
        self.log(f"   -> {kind}: {meta.get('title')} [{', '.join(meta.get('genres') or [])}]")
        if self.mode != "catalog":
            self.place(entry, meta, kind, sub, tgt, file, source_path, display)

    def reset_for_full(self, tgt):
        """Full rescan: drop everything except files already moved into the target folder."""
        lib = self.lib
        kept = {k: e for k, e in lib["files"].items()
                if inside_dir(e["path"], tgt) and os.path.lexists(e["path"])}
        used = {e["meta_key"] for e in kept.values()}
        lib["files"] = kept
        lib["meta"] = {m: v for m, v in lib["meta"].items() if m in used}
        lib["lookups"] = {k: v for k, v in lib["lookups"].items() if v in used}

    def remove_missing(self):
        gone = [k for k, e in self.lib["files"].items() if not os.path.lexists(e["path"])]
        names = []
        for k in gone:
            e = self.lib["files"].pop(k)
            names.append(os.path.basename(e["path"]))
            for l in e.get("links", []):
                try:
                    if os.path.islink(l) or (l.lower().endswith(".lnk") and os.path.isfile(l)):
                        os.remove(l)
                except OSError:
                    pass
        if gone:
            self.stats["removed"] = len(gone)
            sample = ", ".join(names[:3]) + (" ..." if len(names) > 3 else "")
            self.notify(f"{len(gone)} file(s) no longer exist and were removed from the library. e.g. {sample}")

    def purge_orphans(self):
        used = {e["meta_key"] for e in self.lib["files"].values()}
        self.lib["meta"] = {m: v for m, v in self.lib["meta"].items() if m in used}
        self.lib["lookups"] = {k: v for k, v in self.lib["lookups"].items() if v in used}

    def evaluate_series(self, mk):
        meta = self.lib["meta"].get(mk)
        if not meta or not meta.get("imdbID"):
            return
        name = meta.get("title")
        seasons, bad = {}, set()
        for e in self.lib["files"].values():
            if e["meta_key"] != mk:
                continue
            s = e.get("season")
            seasons.setdefault(s, set()).update(e.get("episodes", []))
            if not e.get("episodes"):
                bad.add(s)

        total = str(meta.get("total_seasons") or "")
        if total.isdigit():
            missing_seasons = [s for s in range(1, int(total) + 1) if s not in seasons]
            if missing_seasons:
                self.notify(f"'{name}' is missing Season(s): {format_ranges(missing_seasons)}")

        today = datetime.date.today()
        for season in sorted(s for s in seasons if s is not None):
            if season == 0:
                continue
            if season in bad:
                self.notify(f"Could not read episode numbers in '{name}' Season {season}. "
                            "Missing-episode check skipped for that season.")
                continue
            sdata = self.omdb_get(i=mk, Season=season)
            if not is_ok(sdata):
                continue
            expected = set()
            for ep in sdata.get("Episodes", []):
                num = str(ep.get("Episode", ""))
                if not num.isdigit():
                    continue
                try:
                    released = datetime.datetime.strptime(ep.get("Released", ""), "%Y-%m-%d").date()
                except ValueError:
                    continue
                if released <= today:
                    expected.add(int(num))
            meta.setdefault("season_eps", {})[str(season)] = sorted(expected)
            have = seasons[season]
            missing = expected - have
            if missing:
                extra = have - expected
                msg = (f"'{name}' Season {season}: you have {format_ranges(have)} of {len(expected)} aired; "
                       f"missing Episode(s) {format_ranges(missing)}")
                if extra:
                    msg += f" (episode number(s) {format_ranges(extra)} aren't in OMDb's list; numbering may differ)"
                self.notify(msg)

    def create_lib_files(self, tgt):
        m, st = self.manifest, self.stats
        changed = bool(st["new"] or st["removed"] or m["links"] or m["moves"] or m["dirs"])
        prev = lib_path(tgt, LIB_PREV)
        pending = prev + ".pending"
        try:
            save_json(lib_path(tgt), self.lib)
            export_list_txt(build_rows(self.lib), os.path.join(tgt, LIST_NAME), self.anim_by)
            if changed:  # a run that changed nothing must not overwrite the previous revert point
                if os.path.isfile(pending):
                    os.replace(pending, prev)
                elif os.path.isfile(prev):
                    os.remove(prev)
                save_json(os.path.join(tgt, MANIFEST_NAME), m)
            elif os.path.isfile(pending):
                os.remove(pending)
        except OSError as e:
            self.notify(f"Could not save the library files: {e}")

    def write_report(self, tgt):
        if not self.issues:
            return
        try:
            with open(os.path.join(tgt, REPORT_NAME), "w", encoding="utf-8") as f:
                f.write(f"Media sorter report - {datetime.datetime.now():%Y-%m-%d %H:%M}\n\n")
                for line in self.issues:
                    f.write(f"- {line}\n")
        except OSError as e:
            self.log(f"❗ Could not write the report file: {e}")

    def scan(self, src, tgt, mode, full, anim_sep, anim_by):
        self.mode, self.anim_sep, self.anim_by = mode, anim_sep, anim_by
        self.stats = {"movies": 0, "episodes": 0, "skipped": 0, "not_sorted": 0, "link_failed": 0,
                      "moved": 0, "removed": 0, "new": 0}
        self.manifest = {"links": [], "dirs": [], "moves": [], "mode": mode, "had_previous_library": False,
                         "time": datetime.datetime.now().isoformat(timespec="seconds")}
        self.ensure_dir(tgt)

        cur = lib_path(tgt)
        pending = lib_path(tgt, LIB_PREV) + ".pending"
        if os.path.isfile(cur):  # snapshot so "Revert" can restore the previous library
            try:
                shutil.copy2(cur, pending)
                self.manifest["had_previous_library"] = True
            except OSError as e:
                self.notify(f"Could not back up the previous library: {e}")
        self.lib = load_library(tgt) or new_library()
        if full:
            self.reset_for_full(tgt)

        unsupported = {}
        for root, dirs, files in os.walk(src):
            dirs[:] = [d for d in dirs if not inside_dir(os.path.join(root, d), tgt)]
            rel = os.path.relpath(root, src)
            parts = [] if rel == "." else rel.split(os.sep)
            for file in files:
                ext = os.path.splitext(file)[1].lower()
                display = os.path.join(*parts, file) if parts else file
                if ext not in VIDEO_EXTS:
                    if ext not in IGNORED_EXTS:
                        unsupported.setdefault(ext or "(no extension)", []).append(display)
                    continue
                source_path = os.path.abspath(os.path.join(root, file))
                if os.path.islink(source_path):
                    continue
                if os.path.normcase(source_path) in self.lib["files"]:
                    continue  # already in the library
                if re.search(r"(?i)\bsample\b", file):
                    self.log(f"Skipping sample file: {file}")
                    continue
                if self.abort_api:
                    self.stats["not_sorted"] += 1
                    continue
                self.log(f"Evaluating: {file}")
                self.process_file(source_path, file, parts, tgt)

        self.create_lnk_batch()
        self.remove_missing()
        self.purge_orphans()

        for ext, names in sorted(unsupported.items()):
            sample = ", ".join(names[:3]) + (" ..." if len(names) > 3 else "")
            self.notify(f"{len(names)} file(s) with unsupported format '{ext}' were NOT catalogued. e.g. {sample}")
        if self.stats["not_sorted"]:
            self.notify(f"{self.stats['not_sorted']} video file(s) were not catalogued because OMDb lookups stopped. "
                        "Fix the key/limit and press Update.")
        if self.stats["link_failed"] > MAX_LINK_ALERTS:
            self.notify(f"{self.stats['link_failed'] - MAX_LINK_ALERTS} more failures not listed individually.")

        if self.touched and not self.abort_api:
            self.log("Checking TV library for missing seasons/episodes...")
            for mk in sorted(self.touched):
                if self.abort_api:
                    break
                self.evaluate_series(mk)

        self.create_lib_files(tgt)
        self.write_report(tgt)

        s = self.stats
        action = {"catalog": "No files were touched.",
                  "shortcuts": "Shortcuts created; originals untouched.",
                  "move": f"{s['moved']} file(s) moved."}[mode]
        self.log(f"\nAdded {s['new']} new item(s) ({s['movies']} movie file(s), {s['episodes']} episode file(s)); "
                 f"removed {s['removed']}. {action}")
        self.log("Finished." + (f" {len(self.issues)} alert(s) in the Notification Hub." if self.issues
                                else " No issues found."))
        return self.lib

    # ------------------------------------------------------------- revert
    def revert(self, tgt):
        mpath = os.path.join(tgt, MANIFEST_NAME)
        try:
            with open(mpath, "r", encoding="utf-8") as f:
                manifest = json.load(f)
        except (OSError, ValueError):
            self.notify("Nothing to revert: no record of a previous run was found.")
            return load_library(tgt)

        removed = restored = 0
        for l in manifest.get("links", []):
            try:
                if os.path.islink(l) or (l.lower().endswith(".lnk") and os.path.isfile(l)):
                    os.remove(l)  # only ever deletes links/shortcuts, never real files
                    removed += 1
            except OSError as e:
                self.log(f"❗ Could not remove {l}: {e}")

        for orig, new in reversed(manifest.get("moves", [])):
            if os.path.lexists(new) and not os.path.lexists(orig):
                try:
                    os.makedirs(os.path.dirname(orig), exist_ok=True)
                    shutil.move(new, orig)
                    restored += 1
                except (OSError, shutil.Error) as e:
                    self.notify(f"Could not move back '{new}': {e}")
            else:
                self.notify(f"Could not restore '{orig}' (it is missing from the sorted folder, or something "
                            "already exists at the original location).")

        for d in sorted(manifest.get("dirs", []), key=len, reverse=True):
            try:
                os.rmdir(d)  # only removes folders that are empty
            except OSError:
                pass

        cur, prev = lib_path(tgt), lib_path(tgt, LIB_PREV)
        try:
            if manifest.get("had_previous_library") and os.path.isfile(prev):
                os.replace(prev, cur)
            elif os.path.isfile(cur):
                os.remove(cur)
                lst = os.path.join(tgt, LIST_NAME)
                if os.path.isfile(lst):
                    os.remove(lst)
            os.remove(mpath)
        except OSError as e:
            self.notify(f"Could not restore the previous library file: {e}")

        self.log(f"Reverted last run: removed {removed} shortcut(s), moved {restored} file(s) back, "
                 "restored the previous library.")
        return load_library(tgt)


# ====================================================================
#                                 UI
# ====================================================================
HOVER = "#4a4a55"
ACCENT = "#007acc"


class Tooltip:
    """Small dark tooltip that appears after the pointer rests on a widget."""

    def __init__(self, widget, text, delay=450):
        self.widget, self.text, self.delay = widget, text, delay
        self.tip, self.job = None, None
        widget.bind("<Enter>", self.schedule, add="+")
        widget.bind("<Leave>", self.hide, add="+")
        widget.bind("<ButtonPress>", self.hide, add="+")

    def schedule(self, event=None):
        self.cancel()
        self.job = self.widget.after(self.delay, self.show)

    def cancel(self):
        if self.job:
            try:
                self.widget.after_cancel(self.job)
            except Exception:
                pass
            self.job = None

    def show(self):
        self.job = None
        text = self.text() if callable(self.text) else self.text
        if not text or self.tip:
            return
        try:
            tip = tk.Toplevel(self.widget)
            tip.wm_overrideredirect(True)
            try:
                tip.attributes("-topmost", True)
            except tk.TclError:
                pass
            tk.Label(tip, text=text, bg="#101014", fg="#ffffff", relief="solid", bd=1, padx=8, pady=5,
                     justify="left", wraplength=340, font=("Segoe UI", 9)).pack()
            tip.wm_geometry(f"+{self.widget.winfo_pointerx() + 14}+{self.widget.winfo_pointery() + 18}")
            self.tip = tip
        except tk.TclError:
            self.tip = None

    def hide(self, event=None):
        self.cancel()
        if self.tip is not None:
            try:
                self.tip.destroy()
            except tk.TclError:
                pass
            self.tip = None


class Segmented(tk.Frame):
    """A row of toggle buttons (like All | Movies | Series) with hover effect and pointer cursor."""

    def __init__(self, parent, var, options, tips=None, bg=BG):
        super().__init__(parent, bg=bg)
        self.var, self.labels = var, {}
        for opt in options:
            lb = tk.Label(self, text=opt, bg=FIELD, fg="#ffffff", padx=14, pady=5, cursor="hand2",
                          font=("Segoe UI", 10, "bold"))
            lb.pack(side="left", padx=(0, 2))
            lb.bind("<Button-1>", lambda e, o=opt: self.var.set(o))
            lb.bind("<Enter>", lambda e, o=opt: self.paint(o))
            lb.bind("<Leave>", lambda e: self.paint())
            if tips and opt in tips:
                Tooltip(lb, tips[opt])
            self.labels[opt] = lb
        self.var.trace_add("write", lambda *a: self.paint())
        self.paint()

    def paint(self, hover=None):
        for opt, lb in self.labels.items():
            lb.config(bg=ACCENT if self.var.get() == opt else (HOVER if opt == hover else FIELD))


class MediaManagerApp:
    COLS = ("title", "type", "year", "rated", "imdb", "length", "genres", "category")
    HEADS = {"title": "Title", "type": "Type", "year": "Year", "rated": "Rated", "imdb": "IMDb ★",
             "length": "Length / Episodes", "genres": "Genres", "category": "Animation group"}
    WIDTHS = {"title": 220, "type": 60, "year": 70, "rated": 60, "imdb": 60, "length": 110,
              "genres": 170, "category": 130}
    ANIM_CHOICES = {"Adults / General": "audience", "By rating (PG, TV-MA...)": "rating"}
    ALL_GENRES = "All genres"

    def __init__(self, root):
        self.root = root
        self.root.title("Media Library Sorter")
        self.root.geometry("1200x860")
        self.root.minsize(1000, 700)
        self.root.configure(bg=BG)

        self.source_dir = tk.StringVar(value=DEFAULT_SOURCE_DIR)
        self.target_dir = tk.StringVar(value=DEFAULT_TARGET_DIR)
        self.api_key = tk.StringVar(value=DEFAULT_API_KEY)
        self.mode = tk.StringVar(value="catalog")
        self.anim_sep = tk.BooleanVar(value=True)
        self.anim_choice = tk.StringVar(value="Adults / General")
        self.search_var = tk.StringVar()
        self.type_var = tk.StringVar(value="All")
        self.genre_var = tk.StringVar(value=self.ALL_GENRES)
        self.group_var = tk.BooleanVar(value=False)
        self.key_visible = False
        self.full_view = False

        self.notifications, self.notif_id_counter = [], 0
        self.has_new_notifications = False
        self.notif_hover = False
        self.hub, self.hub_refresh = None, None

        self.msg_queue = queue.Queue()
        self.worker = None
        self.busy = False
        self.lib = None
        self.all_rows = []
        self.rows_by_iid = {}
        self.open_groups = set()
        self.sort_col, self.sort_rev = "title", False
        self.poster_img = None
        self.selected_row = None
        self.similar_keys = []
        self.sim_hover = -1
        self.tree_hover_iid = ""
        self.tree_hover_info = None

        self.setup_styles()
        self.create_widgets()
        for var in (self.search_var, self.type_var, self.genre_var, self.group_var):
            var.trace_add("write", lambda *a: self.refresh_tree())
        self.root.bind("<Escape>", lambda e: self.toggle_full_view() if self.full_view else None)
        self.root.after(100, self.process_queue)
        self.load_library_from_disk()
        self.update_revert_state()

    # ------------------------------------------------------------ styles
    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", background=BG, foreground="#ffffff")
        style.configure("TLabel", background=BG, foreground="#ffffff", font=("Segoe UI", 10))
        style.configure("TButton", background=FIELD, foreground="#ffffff", borderwidth=0,
                        font=("Segoe UI", 10, "bold"))
        style.map("TButton", background=[("active", HOVER)], foreground=[("disabled", "#777777")])
        style.configure("Action.TButton", background=ACCENT, foreground="#ffffff")
        style.map("Action.TButton", background=[("active", "#0098ff"), ("disabled", "#27506b")])
        style.configure("Card.TFrame", background=CARD, relief="flat")
        style.configure("Card.TLabel", background=CARD, foreground="#ffffff", font=("Segoe UI", 10))
        style.configure("Treeview", background=CARD, fieldbackground=CARD, foreground="#ffffff",
                        rowheight=24, borderwidth=0, font=("Segoe UI", 10))
        style.map("Treeview", background=[("selected", ACCENT)])
        style.configure("Treeview.Heading", background=FIELD, foreground="#ffffff",
                        font=("Segoe UI", 10, "bold"), relief="flat")
        style.map("Treeview.Heading", background=[("active", HOVER)])
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", background=FIELD, foreground="#ffffff", padding=(14, 6))
        style.map("TNotebook.Tab", background=[("selected", ACCENT), ("active", HOVER)])
        style.configure("TCombobox", fieldbackground=FIELD, background=FIELD, foreground="#ffffff",
                        arrowcolor="#ffffff")
        style.map("TCombobox", fieldbackground=[("readonly", FIELD)], foreground=[("readonly", "#ffffff")],
                  background=[("active", HOVER)])
        self.root.option_add("*TCombobox*Listbox.background", FIELD)
        self.root.option_add("*TCombobox*Listbox.foreground", "#ffffff")

        # Some Tk versions (8.6.9, bundled with older Pythons) ignore tag colours in Treeview.
        def fixed_map(option):
            return [e for e in style.map("Treeview", query_opt=option) if e[:2] != ("!disabled", "!selected")]

        style.map("Treeview", foreground=fixed_map("foreground"), background=fixed_map("background"))

    def make_entry(self, parent, var, show=None, width=50):
        return tk.Entry(parent, textvariable=var, width=width, bg=FIELD, fg="#ffffff",
                        insertbackground="#ffffff", relief="flat", show=show or "")

    def make_radio(self, parent, text, value):
        return tk.Radiobutton(parent, text=text, variable=self.mode, value=value, bg=CARD, fg="#ffffff",
                              selectcolor=FIELD, activebackground=HOVER, activeforeground="#ffffff",
                              font=("Segoe UI", 10), highlightthickness=0, bd=0, anchor="w", cursor="hand2")

    def make_check(self, parent, text, var, bg=CARD):
        return tk.Checkbutton(parent, text=text, variable=var, bg=bg, fg="#ffffff", selectcolor=FIELD,
                              activebackground=HOVER, activeforeground="#ffffff", font=("Segoe UI", 10),
                              highlightthickness=0, bd=0, cursor="hand2")

    # ----------------------------------------------------------- widgets
    def create_widgets(self):
        tk.Label(self.root, text="🎬 Media Library Sorter", font=("Segoe UI", 16, "bold"),
                 bg=BG, fg="#ffffff").pack(pady=(12, 6), anchor="w", padx=20)

        self.card = ttk.Frame(self.root, style="Card.TFrame", padding=12)
        card = self.card
        card.pack(fill="x", padx=20, pady=4)

        ttk.Label(card, text="Source Folder:", style="Card.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        e1 = self.make_entry(card, self.source_dir)
        e1.grid(row=0, column=1, padx=10, pady=3)
        Tooltip(e1, "The folder that holds your unsorted movies and series.")
        b1 = ttk.Button(card, text="Browse", cursor="hand2", command=lambda: self.browse_folder(self.source_dir))
        b1.grid(row=0, column=2)
        Tooltip(b1, "Pick the source folder.")

        ttk.Label(card, text="Target Folder:", style="Card.TLabel").grid(row=1, column=0, sticky="w", pady=3)
        e2 = self.make_entry(card, self.target_dir)
        e2.grid(row=1, column=1, padx=10, pady=3)
        Tooltip(e2, "Where the library list, posters and (optionally) the sorted folders are kept.\n"
                    "Must be different from the source folder.")
        b2 = ttk.Button(card, text="Browse", cursor="hand2",
                        command=lambda: self.browse_folder(self.target_dir, reload=True))
        b2.grid(row=1, column=2)
        Tooltip(b2, "Pick the target folder. An existing library there is loaded automatically.")

        ttk.Label(card, text="OMDb API Key:", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=3)
        self.key_entry = self.make_entry(card, self.api_key, show="•")
        self.key_entry.grid(row=2, column=1, padx=10, pady=3)
        Tooltip(self.key_entry, "Your OMDb API key (free at omdbapi.com). Used to look up genres, ratings, "
                                "posters and runtimes.")
        kb = tk.Frame(card, bg=CARD)
        kb.grid(row=2, column=2, sticky="w")
        self.show_btn = ttk.Button(kb, text="Show", width=6, cursor="hand2", command=self.toggle_key)
        self.show_btn.pack(side="left", padx=(0, 4))
        self.copy_btn = ttk.Button(kb, text="Copy", width=8, cursor="hand2", command=self.copy_key)
        self.copy_btn.pack(side="left")
        Tooltip(self.show_btn, "Show or hide the key.")
        Tooltip(self.copy_btn, "Copy the key to the clipboard.")

        modes = tk.Frame(card, bg=CARD)
        modes.grid(row=0, column=3, rowspan=3, sticky="nw", padx=(20, 0))
        tk.Label(modes, text="What to do with the files:", bg=CARD, fg="#ffffff",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        r1 = self.make_radio(modes, "Library list only (recommended): files untouched", "catalog")
        r2 = self.make_radio(modes, "List + make shortcuts in sorted folders", "shortcuts")
        r3 = self.make_radio(modes, "List + MOVE the original files", "move")
        for r in (r1, r2, r3):
            r.pack(fill="x")
        Tooltip(r1, "Builds the browsable list only. Nothing is created or moved on disk.")
        Tooltip(r2, "Also creates shortcuts to your files, sorted into Movies / Series / Animation "
                    "genre folders. Originals stay where they are.")
        Tooltip(r3, "Moves your original files into the sorted folders. You'll be asked to confirm, "
                    "and 'Revert last run' can undo it.")
        anim = tk.Frame(modes, bg=CARD)
        anim.pack(fill="x", pady=(6, 0))
        ck = self.make_check(anim, "Separate animation:", self.anim_sep)
        ck.pack(side="left")
        Tooltip(ck, "Puts animated titles in their own Animation folder, split by audience or rating.")
        cb = ttk.Combobox(anim, textvariable=self.anim_choice, values=list(self.ANIM_CHOICES), width=24,
                          state="readonly", cursor="hand2")
        cb.pack(side="left", padx=6)
        Tooltip(cb, "Adults = R / NC-17 / TV-MA. Everything else is General. No rating = Unrated.")
        self.anim_choice.trace_add("write", lambda *a: self.refresh_tree())

        self.control = tk.Frame(self.root, bg=BG)
        control = self.control
        control.pack(fill="x", padx=20, pady=8)
        self.scan_btn = ttk.Button(control, text="⚡ Scan (full)", style="Action.TButton", cursor="hand2",
                                   command=lambda: self.start_scan(True), padding=8)
        self.update_btn = ttk.Button(control, text="🔄 Update (new files)", style="Action.TButton",
                                     cursor="hand2", command=lambda: self.start_scan(False), padding=8)
        self.revert_btn = ttk.Button(control, text="↩ Revert last run", cursor="hand2",
                                     command=self.start_revert, padding=8)
        self.save_btn = ttk.Button(control, text="💾 Save list (.txt)", cursor="hand2",
                                   command=self.save_list, padding=8)
        self.help_btn = ttk.Button(control, text="❔ Help", cursor="hand2", command=self.open_help, padding=8)
        for b in (self.scan_btn, self.update_btn, self.revert_btn, self.save_btn, self.help_btn):
            b.pack(side="left", padx=(0, 8))
        Tooltip(self.scan_btn, "Look at every file again and rebuild the library from scratch "
                               "(uses more OMDb requests).")
        Tooltip(self.update_btn, "Only look at new files, and drop entries for files that are gone. "
                                 "Fast and uses very few requests.")
        Tooltip(self.revert_btn, "Undo the last run: remove its shortcuts, move moved files back and "
                                 "restore the previous list.")
        Tooltip(self.save_btn, "Save the list you are looking at to a neat .txt file, sorted by genre.")
        Tooltip(self.help_btn, "Open the README with instructions.")

        self.notif_canvas = tk.Canvas(control, width=170, height=40, bg=BG, highlightthickness=0,
                                      cursor="hand2")
        self.notif_canvas.pack(side="right")
        self.notif_canvas.bind("<Button-1>", lambda e: self.open_notification_center())
        self.notif_canvas.bind("<Enter>", lambda e: self.set_notif_hover(True))
        self.notif_canvas.bind("<Leave>", lambda e: self.set_notif_hover(False))
        Tooltip(self.notif_canvas, "Alerts: missing episodes, unsupported files, best-guess matches...")
        self.draw_notification_button()

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=20, pady=(0, 16))
        lib_tab = tk.Frame(self.notebook, bg=BG)
        log_tab = tk.Frame(self.notebook, bg=BG)
        self.notebook.add(lib_tab, text="📚 Library")
        self.notebook.add(log_tab, text="Log")

        # ---- library tab: filter bars
        bar = tk.Frame(lib_tab, bg=BG)
        bar.pack(fill="x", pady=(8, 2))
        ttk.Label(bar, text="Search:").pack(side="left")
        se = self.make_entry(bar, self.search_var, width=26)
        se.pack(side="left", padx=8)
        Tooltip(se, "Type part of a title, genre or rating (for example: comedy, TV-MA, matrix).")
        self.type_switch = Segmented(bar, self.type_var, ["All", "Movies", "Series"], tips={
            "All": "Show movies and series together.", "Movies": "Show movies only.",
            "Series": "Show TV series only."})
        self.type_switch.pack(side="left", padx=(6, 12))
        ttk.Label(bar, text="Genre:").pack(side="left")
        self.genre_combo = ttk.Combobox(bar, textvariable=self.genre_var, values=[self.ALL_GENRES], width=18,
                                        state="readonly", cursor="hand2")
        self.genre_combo.pack(side="left", padx=8)
        Tooltip(self.genre_combo, "Show only one genre. Combine it with the Movies / Series switch, "
                                  "e.g. Comedy + Series.")
        self.count_label = ttk.Label(bar, text="")
        self.count_label.pack(side="right")

        bar2 = tk.Frame(lib_tab, bg=BG)
        bar2.pack(fill="x", pady=(2, 6))
        gck = self.make_check(bar2, "Group by genre", self.group_var, bg=BG)
        gck.pack(side="left")
        Tooltip(gck, "Show collapsible genre sections. A title with several genres appears in each.")
        self.expand_btn = ttk.Button(bar2, text="▾ Expand all", cursor="hand2",
                                     command=lambda: self.set_all_groups(True))
        self.expand_btn.pack(side="left", padx=(10, 4))
        self.collapse_btn = ttk.Button(bar2, text="▸ Collapse all", cursor="hand2",
                                       command=lambda: self.set_all_groups(False))
        self.collapse_btn.pack(side="left")
        Tooltip(self.expand_btn, "Open every genre section (needs 'Group by genre').")
        Tooltip(self.collapse_btn, "Close every genre section (needs 'Group by genre').")
        self.full_btn = ttk.Button(bar2, text="⤢ Full view", cursor="hand2", command=self.toggle_full_view)
        self.full_btn.pack(side="right")
        Tooltip(self.full_btn, "Hide the settings panel so the library fills the window. "
                               "Press Esc or click again to bring it back.")

        # ---- library tab: table + details
        split = tk.Frame(lib_tab, bg=BG)
        split.pack(fill="both", expand=True)
        left = tk.Frame(split, bg=BG)
        left.pack(side="left", fill="both", expand=True)
        self.tree = ttk.Treeview(left, columns=self.COLS, show="headings", selectmode="browse")
        for c in self.COLS:
            self.tree.heading(c, text=self.HEADS[c], command=lambda col=c: self.sort_by(col))
            self.tree.column(c, width=self.WIDTHS[c], anchor="w")
        self.tree.column("#0", width=150, minwidth=60, stretch=False)
        self.tree.heading("#0", text="Genre")
        tsb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tsb.set)
        tsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.tag_configure("hover", background="#41414c")
        self.tree.tag_configure("group", background="#34343d", font=("Segoe UI", 10, "bold"))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.on_select())
        self.tree.bind("<<TreeviewOpen>>", lambda e: self.track_group(True))
        self.tree.bind("<<TreeviewClose>>", lambda e: self.track_group(False))
        self.tree.bind("<Double-1>", self.on_tree_double)
        self.tree.bind("<Motion>", self.on_tree_motion)
        self.tree.bind("<Leave>", lambda e: self.on_tree_leave())
        self.tree_tip = Tooltip(self.tree, self.tree_tip_text)

        detail = tk.Frame(split, bg=CARD, width=320)
        detail.pack(side="right", fill="y", padx=(10, 0))
        detail.pack_propagate(False)
        self.poster_label = tk.Label(detail, text="Select a title", bg=CARD, fg="#8e8e93",
                                     width=26, height=10, font=("Segoe UI", 10, "italic"))
        self.poster_label.pack(pady=(10, 6))

        self.detail_nb = ttk.Notebook(detail)
        self.detail_nb.pack(fill="both", expand=True, padx=8)
        info_tab = tk.Frame(self.detail_nb, bg=CARD)
        sim_tab = tk.Frame(self.detail_nb, bg=CARD)
        self.detail_nb.add(info_tab, text="Details")
        self.detail_nb.add(sim_tab, text="More like this")
        self.info_text = tk.Text(info_tab, bg=CARD, fg="#ffffff", font=("Segoe UI", 10), wrap="word",
                                 relief="flat", height=8, state="disabled", width=34)
        self.info_text.pack(fill="both", expand=True, padx=4, pady=4)
        self.sim_hint = tk.Label(sim_tab, text="", bg=CARD, fg="#8e8e93", font=("Segoe UI", 9, "italic"),
                                 wraplength=280, justify="left", anchor="w")
        self.sim_hint.pack(fill="x", padx=6, pady=(6, 2))
        self.sim_list = tk.Listbox(sim_tab, bg=CARD, fg="#ffffff", selectbackground=ACCENT,
                                   activestyle="none", highlightthickness=0, bd=0, font=("Segoe UI", 10),
                                   cursor="hand2", exportselection=False)
        self.sim_list.pack(fill="both", expand=True, padx=4, pady=4)
        self.sim_list.bind("<Motion>", self.on_sim_motion)
        self.sim_list.bind("<Leave>", lambda e: self.clear_sim_hover())
        self.sim_list.bind("<ButtonRelease-1>", self.on_sim_click)
        Tooltip(self.sim_list, "Similar titles from your library (shared genres, rating, year). "
                               "Click one to jump to it.")

        btns = tk.Frame(detail, bg=CARD)
        btns.pack(fill="x", padx=8, pady=8)
        self.open_folder_btn = ttk.Button(btns, text="📂 Folder", width=9, cursor="hand2",
                                          command=lambda: self.open_selected(file=False))
        self.open_file_btn = ttk.Button(btns, text="▶ File", width=7, cursor="hand2",
                                        command=lambda: self.open_selected(file=True))
        self.imdb_btn = ttk.Button(btns, text="🌐 IMDb", width=8, cursor="hand2", command=self.open_imdb)
        for b in (self.open_folder_btn, self.open_file_btn, self.imdb_btn):
            b.pack(side="left", padx=(0, 4))
        Tooltip(self.open_folder_btn, "Open the folder that contains this title in Explorer.")
        Tooltip(self.open_file_btn, "Play the movie file with your default player (movies only).")
        Tooltip(self.imdb_btn, "Open this title's IMDb page. It has a 'More like this' section with "
                               "recommendations beyond your library.")

        # ---- log tab
        self.console = tk.Text(log_tab, bg="#121214", fg="#a8ffb2", insertbackground="white",
                               font=("Consolas", 10), state="disabled", wrap="word")
        lsb = ttk.Scrollbar(log_tab, orient="vertical", command=self.console.yview)
        self.console.configure(yscrollcommand=lsb.set)
        lsb.pack(side="right", fill="y")
        self.console.pack(side="left", fill="both", expand=True)

    # ---------------------------------------------------------- small actions
    def browse_folder(self, var, reload=False):
        selected = filedialog.askdirectory()
        if selected:
            var.set(os.path.abspath(selected))
            if reload:
                self.load_library_from_disk()
                self.update_revert_state()

    def toggle_key(self):
        self.key_visible = not self.key_visible
        self.key_entry.config(show="" if self.key_visible else "•")
        self.show_btn.config(text="Hide" if self.key_visible else "Show")

    def copy_key(self):
        key = self.api_key.get().strip()
        if not key:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(key)
        self.root.update()
        self.copy_btn.config(text="Copied ✓")
        self.root.after(1500, lambda: self.copy_btn.config(text="Copy"))

    def toggle_full_view(self):
        self.full_view = not self.full_view
        if self.full_view:
            self.card.pack_forget()
            self.full_btn.config(text="⤡ Show settings")
        else:
            self.card.pack(fill="x", padx=20, pady=4, before=self.control)
            self.full_btn.config(text="⤢ Full view")

    def open_help(self):
        here = os.path.dirname(os.path.abspath(__file__))
        readme = os.path.join(here, "README.txt")
        if os.path.isfile(readme):
            try:
                open_path(readme)
                return
            except Exception as e:
                messagebox.showerror("Could not open", str(e))
                return
        messagebox.showinfo("Help", "README.txt was not found next to the program.\n\n"
                                    "Quick start: set the source and target folders, press Scan (full), then "
                                    "browse the Library tab.")

    @property
    def anim_by(self):
        return self.ANIM_CHOICES.get(self.anim_choice.get(), "audience")

    # ------------------------------------------------------- library view
    def load_library_from_disk(self):
        self.lib = load_library(self.target_dir.get().strip())
        self.refresh_tree()

    def filter_type(self, rows):
        t = self.type_var.get()
        if t == "Movies":
            return [r for r in rows if r["kind"] == "movie"]
        if t == "Series":
            return [r for r in rows if r["kind"] == "series"]
        return rows

    def apply_filters(self, rows):
        g = self.genre_var.get()
        if g != self.ALL_GENRES:
            rows = [r for r in rows if g in (r["meta"].get("genres") or [])]
        q = self.search_var.get().strip().lower()
        if q:
            def hay(r):
                m = r["meta"]
                return " ".join([r["title"], m.get("rated") or "", " ".join(m.get("genres") or []),
                                 category_text(r, self.anim_by)]).lower()
            rows = [r for r in rows if q in hay(r)]
        return rows

    def sorted_rows(self, rows):
        keys = {
            "title": lambda r: r["title"].lower(),
            "type": lambda r: r["kind"],
            "year": lambda r: r["year_num"],
            "rated": lambda r: str(r["meta"].get("rated") or ""),
            "imdb": lambda r: r["imdb"] if r["imdb"] is not None else -1,
            "length": lambda r: runtime_minutes(r["meta"].get("runtime")) if r["kind"] == "movie"
            else len(r["entries"]),
            "genres": lambda r: ", ".join(r["meta"].get("genres") or []).lower(),
            "category": lambda r: category_text(r, self.anim_by),
        }
        return sorted(rows, key=keys[self.sort_col], reverse=self.sort_rev)

    def sort_by(self, col):
        if self.sort_col == col:
            self.sort_rev = not self.sort_rev
        else:
            self.sort_col, self.sort_rev = col, col in ("imdb", "year")
        self.refresh_tree()

    def current_rows(self):
        rows = build_rows(self.lib) if self.lib else []
        return self.sorted_rows(self.apply_filters(self.filter_type(rows)))

    def refresh_tree(self):
        if not hasattr(self, "tree") or not hasattr(self, "expand_btn"):
            return
        self.all_rows = build_rows(self.lib) if self.lib else []
        type_rows = self.filter_type(self.all_rows)

        # genre choices depend on the Movies / Series switch
        genres = sorted({g for r in type_rows for g in (r["meta"].get("genres") or [])},
                        key=lambda g: (g == "Unknown", g.lower()))
        values = [self.ALL_GENRES] + genres
        self.genre_combo.config(values=values)
        if self.genre_var.get() not in values:
            self.genre_var.set(self.ALL_GENRES)  # triggers a fresh refresh
            return

        rows = self.sorted_rows(self.apply_filters(type_rows))
        self.tree.delete(*self.tree.get_children())
        self.rows_by_iid = {}
        self.tree_hover_iid = ""
        grouped = self.group_var.get()
        sel_genre = self.genre_var.get()

        if not grouped:
            self.tree.configure(show="headings")
            for i, r in enumerate(rows):
                iid = str(i)
                self.rows_by_iid[iid] = r
                self.tree.insert("", "end", iid=iid, values=row_values(r, self.anim_by))
        else:
            self.tree.configure(show="tree headings")
            by_genre = {}
            for r in rows:
                for g in (r["meta"].get("genres") or ["Unknown"]):
                    if sel_genre != self.ALL_GENRES and g != sel_genre:
                        continue
                    by_genre.setdefault(g, []).append(r)
            force_open = bool(self.search_var.get().strip()) or sel_genre != self.ALL_GENRES
            n = 0
            for g in sorted(by_genre, key=lambda x: (x == "Unknown", x.lower())):
                gid = f"g:{g}"
                self.tree.insert("", "end", iid=gid, text=f"{g}  ({len(by_genre[g])})", tags=("group",),
                                 open=force_open or gid in self.open_groups)
                for r in by_genre[g]:
                    n += 1
                    iid = f"{n}|{g}"
                    self.rows_by_iid[iid] = r
                    self.tree.insert(gid, "end", iid=iid, values=row_values(r, self.anim_by))

        state = "normal" if grouped else "disabled"
        self.expand_btn.config(state=state)
        self.collapse_btn.config(state=state)
        self.count_label.config(text=f"{len(rows)} shown / {len(self.all_rows)} titles")
        self.selected_row = None
        self.show_details(None)

    def track_group(self, opened):
        iid = self.tree.focus()
        if iid.startswith("g:"):
            (self.open_groups.add if opened else self.open_groups.discard)(iid)

    def set_all_groups(self, opened):
        for iid in self.tree.get_children():
            if iid.startswith("g:"):
                self.tree.item(iid, open=opened)
                (self.open_groups.add if opened else self.open_groups.discard)(iid)

    # ---- hover effects on the table
    def on_tree_motion(self, event):
        region = self.tree.identify_region(event.x, event.y)
        iid = self.tree.identify_row(event.y) if region in ("cell", "tree") else ""
        col = None
        if region == "heading":
            cid = self.tree.identify_column(event.x)
            idx = int(cid[1:]) - 1 if cid[1:].isdigit() else -1
            col = self.COLS[idx] if 0 <= idx < len(self.COLS) else None
        self.tree.config(cursor="hand2" if (region == "heading" or iid) else "")
        info = ("heading", col) if region == "heading" else (("row", iid) if iid else None)
        if info != self.tree_hover_info:
            self.tree_hover_info = info
            self.tree_tip.hide()
            if info:
                self.tree_tip.schedule()
        if iid != self.tree_hover_iid:
            self.set_row_hover(iid)

    def set_row_hover(self, iid):
        old = self.tree_hover_iid
        if old and self.tree.exists(old) and not old.startswith("g:"):
            self.tree.item(old, tags=())
        self.tree_hover_iid = iid
        if iid and not iid.startswith("g:") and self.tree.exists(iid) and iid not in self.tree.selection():
            self.tree.item(iid, tags=("hover",))

    def on_tree_leave(self):
        self.tree_hover_info = None
        self.tree_tip.hide()
        self.set_row_hover("")
        self.tree.config(cursor="")

    def tree_tip_text(self):
        info = self.tree_hover_info
        if not info:
            return ""
        if info[0] == "heading":
            return f"Click to sort by {self.HEADS.get(info[1], 'this column')}. Click again to reverse."
        iid = info[1]
        if iid.startswith("g:"):
            return "Double-click to open or close this genre."
        row = self.rows_by_iid.get(iid)
        if not row:
            return ""
        m = row["meta"]
        year = f" ({m.get('year')})" if m.get("year") else ""
        bits = [f"{row['title']}{year}",
                f"Rated {m.get('rated') or '-'}  |  IMDb {m.get('imdb_rating') or '-'}  |  {length_text(row) or '-'}",
                ", ".join(m.get("genres") or [])]
        bits.append("Double-click to " + ("play" if row["kind"] == "movie" else "open the folder"))
        return "\n".join(bits)

    def on_tree_double(self, event):
        iid = self.tree.identify_row(event.y)
        if iid and iid in self.rows_by_iid:
            self.open_selected(file=True)

    def on_select(self):
        sel = self.tree.selection()
        row = self.rows_by_iid.get(sel[0]) if sel else None
        if row:
            self.tree.item(sel[0], tags=())  # a selected row shows the selection colour, not the hover one
        self.selected_row = row
        self.show_details(row)

    # ---- details panel
    def set_info(self, text):
        self.info_text.config(state="normal")
        self.info_text.delete("1.0", tk.END)
        self.info_text.insert(tk.END, text)
        self.info_text.config(state="disabled")

    def set_poster_text(self, text):
        self.poster_img = None
        self.poster_label.config(image="", text=text, width=26, height=10)

    def show_details(self, row):
        self.fill_similar(row)
        if not row:
            self.set_info("")
            self.set_poster_text("Select a title")
            return
        self.set_info(detail_text(row, self.anim_by))
        self.open_file_btn.config(state="normal" if row["kind"] == "movie" else "disabled")
        meta = row["meta"]
        self.imdb_btn.config(state="normal" if meta.get("imdbID") else "disabled")
        url, imdb = meta.get("poster"), meta.get("imdbID")
        if not url or not imdb:
            self.set_poster_text("No poster available")
            return
        if not HAVE_PIL:
            self.set_poster_text("Posters need Pillow:\npip install pillow")
            return
        path = os.path.join(self.target_dir.get().strip(), POSTER_DIR, f"{imdb}.jpg")
        if os.path.isfile(path):
            self.display_poster(path)
        else:
            self.set_poster_text("Loading poster...")
            threading.Thread(target=self.fetch_poster, args=(url, path, imdb), daemon=True).start()

    def fetch_poster(self, url, path, imdb):
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=15) as r, open(path, "wb") as f:
                f.write(r.read())
            self.msg_queue.put(("poster", (imdb, path)))
        except Exception:
            self.msg_queue.put(("poster", (imdb, None)))

    def display_poster(self, path):
        try:
            img = Image.open(path)
            img.thumbnail((170, 250))
            self.poster_img = ImageTk.PhotoImage(img)
            self.poster_label.config(image=self.poster_img, text="", width=img.width, height=img.height)
        except Exception:
            self.set_poster_text("Poster unavailable")

    # ---- "More like this"
    def fill_similar(self, row):
        self.sim_list.delete(0, tk.END)
        self.similar_keys = []
        self.sim_hover = -1
        if not row:
            self.sim_hint.config(text="Select a title to see similar ones from your library.")
            return
        sims = similar_rows(row, self.all_rows)
        if not sims:
            self.sim_hint.config(text="Nothing similar in your library yet. Try the IMDb button for "
                                      "recommendations beyond it.")
            return
        top = [g for g in (row["meta"].get("genres") or []) if g != "Unknown"][:3]
        self.sim_hint.config(text=f"From your library, based on {', '.join(top)} (plus rating and year):")
        for r in sims:
            m = r["meta"]
            year = f" ({str(m.get('year') or '')[:4]})" if m.get("year") else ""
            star = f"  ★{m.get('imdb_rating')}" if m.get("imdb_rating") else ""
            icon = "🎬" if r["kind"] == "movie" else "📺"
            self.sim_list.insert(tk.END, f"{icon} {r['title']}{year}{star}")
            self.similar_keys.append(row_key(r))

    def on_sim_motion(self, event):
        idx = self.sim_list.nearest(event.y)
        box = self.sim_list.bbox(idx) if idx >= 0 else None
        if not box or event.y > box[1] + box[3] or idx >= len(self.similar_keys):
            self.clear_sim_hover()
            return
        if idx != self.sim_hover:
            self.clear_sim_hover()
            self.sim_list.itemconfig(idx, bg="#41414c")
            self.sim_hover = idx

    def clear_sim_hover(self):
        if 0 <= self.sim_hover < self.sim_list.size():
            self.sim_list.itemconfig(self.sim_hover, bg=CARD)
        self.sim_hover = -1

    def on_sim_click(self, event):
        idx = self.sim_list.nearest(event.y)
        box = self.sim_list.bbox(idx) if idx >= 0 else None
        if box and event.y <= box[1] + box[3] and 0 <= idx < len(self.similar_keys):
            self.jump_to(self.similar_keys[idx])

    def select_key(self, key):
        for iid, r in self.rows_by_iid.items():
            if row_key(r) == key:
                parent = self.tree.parent(iid)
                if parent:
                    self.tree.item(parent, open=True)
                    self.open_groups.add(parent)
                self.tree.selection_set(iid)
                self.tree.focus(iid)
                self.tree.see(iid)
                return True
        return False

    def jump_to(self, key):
        if not self.select_key(key):  # hidden by a filter: clear the filters and try again
            self.search_var.set("")
            self.type_var.set("All")
            self.genre_var.set(self.ALL_GENRES)
            self.refresh_tree()
            self.select_key(key)

    # ---- open things
    def open_selected(self, file):
        row = self.selected_row
        if not row:
            return
        target = row["entries"][0]["path"] if (file and row["kind"] == "movie") else row_folder(row)
        if not os.path.lexists(target):
            messagebox.showerror("Not found", f"This path no longer exists:\n{target}\n\n"
                                              "Press Update to refresh the list.")
            return
        try:
            open_path(target)
        except Exception as e:
            messagebox.showerror("Could not open", str(e))

    def open_imdb(self):
        row = self.selected_row
        imdb = row["meta"].get("imdbID") if row else None
        if imdb:
            webbrowser.open(f"https://www.imdb.com/title/{imdb}/")

    def save_list(self):
        if not self.lib or not self.lib["files"]:
            messagebox.showinfo("Nothing to save", "The library is empty. Run a scan first.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".txt", initialfile="media_library.txt",
                                            filetypes=[("Text file", "*.txt")])
        if not path:
            return
        genre = self.genre_var.get()
        try:  # saves what the list currently shows (Movies/Series switch, genre, search)
            export_list_txt(self.current_rows(), path, self.anim_by,
                            only_genre=None if genre == self.ALL_GENRES else genre)
            messagebox.showinfo("Saved", f"List saved to:\n{path}")
        except OSError as e:
            messagebox.showerror("Could not save", str(e))

    # --------------------------------------------- thread-safe messaging
    def log(self, message):
        self.msg_queue.put(("log", message))

    def notify(self, message):
        self.msg_queue.put(("notify", message))

    def process_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.console.config(state="normal")
                    self.console.insert(tk.END, payload + "\n")
                    self.console.see(tk.END)
                    self.console.config(state="disabled")
                elif kind == "notify":
                    self.add_notification(payload)
                elif kind == "library":
                    self.lib = payload
                    self.refresh_tree()
                elif kind == "poster":
                    imdb, path = payload
                    cur = self.selected_row
                    if cur and cur["meta"].get("imdbID") == imdb:
                        if path:
                            self.display_poster(path)
                        else:
                            self.set_poster_text("Poster unavailable")
                elif kind == "done":
                    self.set_busy(False)
                    self.update_revert_state()
        except queue.Empty:
            pass
        self.root.after(100, self.process_queue)

    def set_busy(self, busy):
        self.busy = busy
        for b in (self.scan_btn, self.update_btn, self.revert_btn, self.save_btn):
            b.config(state="disabled" if busy else "normal")

    def update_revert_state(self):
        tgt = self.target_dir.get().strip()
        has = os.path.isfile(os.path.join(tgt, MANIFEST_NAME))
        self.revert_btn.config(state="normal" if has and not self.busy else "disabled")

    # --------------------------------------------------- notification hub
    def set_notif_hover(self, hover):
        self.notif_hover = hover
        self.draw_notification_button()

    def draw_notification_button(self):
        self.notif_canvas.delete("all")
        self.notif_canvas.create_rectangle(5, 5, 165, 35, fill=HOVER if self.notif_hover else FIELD, outline="")
        self.notif_canvas.create_text(75, 20, text="Notification Hub", fill="#ffffff",
                                      font=("Segoe UI", 10, "bold"))
        if self.has_new_notifications:
            self.notif_canvas.create_oval(145, 10, 155, 20, fill="#ff3b30", outline="")

    def hub_is_open(self):
        try:
            return self.hub is not None and bool(self.hub.winfo_exists())
        except tk.TclError:
            return False

    def add_notification(self, text):
        self.notif_id_counter += 1
        self.notifications.append({"id": self.notif_id_counter, "text": text})
        if self.hub_is_open() and self.hub_refresh:
            self.hub_refresh()
        else:
            self.has_new_notifications = True
            self.draw_notification_button()

    def open_notification_center(self):
        self.has_new_notifications = False
        self.draw_notification_button()
        if self.hub_is_open():
            self.hub.lift()
            if self.hub_refresh:
                self.hub_refresh()
            return

        hub = tk.Toplevel(self.root)
        self.hub = hub
        hub.title("Notification Hub")
        hub.geometry("640x470")
        hub.configure(bg=CARD)
        hub.transient(self.root)

        def on_close():
            self.hub_refresh = None
            self.hub = None
            hub.destroy()

        hub.protocol("WM_DELETE_WINDOW", on_close)
        header = tk.Frame(hub, bg=CARD)
        header.pack(fill="x", padx=10, pady=10)
        tk.Label(header, text="Alerts", font=("Segoe UI", 12, "bold"), bg=CARD, fg="#ffffff").pack(side="left")

        def clear_all():
            self.notifications = []
            refresh_list()

        ca = tk.Button(header, text="Clear all", bg=FIELD, fg="#ffffff", bd=0, padx=10, cursor="hand2",
                       activebackground=HOVER, activeforeground="#ffffff", command=clear_all)
        ca.pack(side="right")
        Tooltip(ca, "Dismiss every alert.")

        body = tk.Frame(hub, bg=CARD)
        body.pack(fill="both", expand=True, padx=10, pady=5)
        canvas = tk.Canvas(body, bg=CARD, highlightthickness=0)
        scrollbar = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
        content = tk.Frame(canvas, bg=CARD)
        window_id = canvas.create_window((0, 0), window=content, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        content.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(window_id, width=e.width))
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        hub.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        def dismiss(alert_id):
            self.notifications = [n for n in self.notifications if n["id"] != alert_id]
            refresh_list()

        def refresh_list():
            for w in content.winfo_children():
                w.destroy()
            if not self.notifications:
                tk.Label(content, text="No active warnings or alerts.", bg=CARD, fg="#8e8e93",
                         font=("Segoe UI", 10, "italic")).pack(pady=40)
                return
            for alert in self.notifications:
                row = tk.Frame(content, bg=FIELD)
                row.pack(fill="x", pady=4, padx=5)
                x = tk.Button(row, text="✕", bg=FIELD, fg="#ff453a", activebackground="#ff453a",
                              activeforeground="white", bd=0, font=("Segoe UI", 10, "bold"), cursor="hand2",
                              command=lambda aid=alert["id"]: dismiss(aid))
                x.pack(side="right", padx=10)
                Tooltip(x, "Dismiss this alert.")
                tk.Label(row, text=alert["text"], bg=FIELD, fg="#ffffff", font=("Segoe UI", 10),
                         justify="left", anchor="w", wraplength=480).pack(
                    side="left", fill="x", expand=True, padx=10, pady=8)

        self.hub_refresh = refresh_list
        refresh_list()

    # ------------------------------------------------------------- tasks
    def make_engine(self):
        return Engine(self.api_key.get().strip(), self.log, self.notify)

    def run_task(self, fn):
        if self.busy:
            return
        self.set_busy(True)

        def wrapper():
            try:
                fn()
            except Exception as e:
                self.notify(f"Unexpected error: {type(e).__name__}: {e}")
                self.log(f"❗ Unexpected error: {type(e).__name__}: {e}")
            finally:
                self.msg_queue.put(("done", None))  # always re-enables the buttons

        self.worker = threading.Thread(target=wrapper, daemon=True)
        self.worker.start()

    def start_scan(self, full):
        src, tgt = self.source_dir.get().strip(), self.target_dir.get().strip()
        if not src or not tgt or not os.path.isdir(src):
            messagebox.showerror("Path Error", "Please check the source and target folders.")
            return
        if not self.api_key.get().strip():
            messagebox.showerror("API Key Missing", "Enter your OMDb API key first.")
            return
        if os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(tgt)):
            messagebox.showerror("Path Error", "Source and target folders must be different.")
            return
        mode = self.mode.get()
        if mode == "move" and not messagebox.askyesno(
                "Move original files?",
                "Move mode will MOVE your original video files out of the source folder into the "
                "sorted folders (extra genres get shortcuts to the moved file).\n\n"
                "You can undo the last run with 'Revert last run'. Continue?",
                icon="warning", default="no"):
            return
        if not full and not load_library(tgt):
            full = True
            self.log("No saved library found, running a full scan instead.")

        self.notifications = []
        self.has_new_notifications = False
        self.draw_notification_button()
        if self.hub_is_open() and self.hub_refresh:
            self.hub_refresh()

        eng = self.make_engine()
        sep, by = self.anim_sep.get(), self.anim_by
        self.log(f"{'Full scan' if full else 'Update'} started. Mode: {mode}.")

        def job():
            lib = eng.scan(src, tgt, mode, full, sep, by)
            self.msg_queue.put(("library", lib))

        self.run_task(job)

    def start_revert(self):
        tgt = self.target_dir.get().strip()
        if not messagebox.askyesno(
                "Revert last run?",
                "This removes the shortcuts made by the last run, moves any moved files back to where "
                "they were, and restores the previous library list.\n\nContinue?", default="no"):
            return
        eng = self.make_engine()

        def job():
            lib = eng.revert(tgt)
            self.msg_queue.put(("library", lib))

        self.run_task(job)


if __name__ == "__main__":
    window = tk.Tk()
    app = MediaManagerApp(window)
    window.mainloop()
