# %% [markdown]
# # Urban rhythms: from field notes to one table of observations
#
# Reads a shared spreadsheet of field notes and writes one row per observation, with:
# - `description`: the original text
# - `people_active` (using the space), `people_passing` (just passing through), `people_total`
# - who: `men`, `women`, `gender_undetermined` and `children`, `teenagers`, `adults`, `older_adults`, `age_undetermined`
# - `activity_main` and `activity_detail` (people per activity)
# - coordinates of the place (optional): RD New (`x_rd`, `y_rd`, EPSG:28992) and `lat`, `lon` (WGS84)
#
# **No data is included in this repository.** You bring your own spreadsheet and set the options in the Configuration section.
#
# ## Layout the code expects
# One sheet (tab) per period, for example one per week. Each sheet has:
# - a row with the word `PLACES` in one cell. The row right below it holds the place names, from the third column onwards
# - column A: the day, written with day and month as numbers (for example `Mon 5-10`). Only filled on the first row of each day
# - column B: the time block (for example `08:00-11:00`)
# - one row per day and time block. Each cell holds the notes of one place in that block
# - several observations can share a cell. Each one starts with the observer name and, if known, the exact time (`Name 14:35 text`)
#
# ## Read this before using the numbers
# - Everything is rule-based on English text, no AI model is used. Counts are people seen per observation, not unique people.
# - Vague words ("some", "many", a bare plural like "kids") get a fixed estimate (see `VAGUE`). Flagged in `review_flag`.
# - "Passing" = the text says walking, cycling, crossing, passing, driving, leaving, arriving. Everything else counts as active use.
# - Gender and age come from the words used ("woman", "boys", "older men"). When the text does not say, it is "undetermined".
# - Check `review_flag` before quoting a number.
#
# ## Privacy
# Raw notes can contain observer names and descriptions of people. Do not publish them. Share only the processed table,
# after checking the `description` column, or share counts per place and time block.

# %% Setup
import os, re, difflib, datetime as dt, warnings
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")
pd.set_option("display.width", 220)
pd.set_option("display.max_colwidth", 80)
os.makedirs("outputs", exist_ok=True)

try:
    from pyproj import Transformer
except ImportError:
    import subprocess, sys
    subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pyproj"], check=True)
    from pyproj import Transformer

# %% Configuration (edit here)
SOURCE = "xlsx"    # "sheet" = read a Google Sheet directly (asks for your Google login) | "xlsx" = uploaded file
SHEET_URL = ""     # only used if SOURCE == "sheet". Paste the link of your own sheet. Do not commit it to a public repository
XLSX_PATH = "fieldwork.xlsx"   # only used if SOURCE == "xlsx". If the file is missing in Colab, you will be asked to upload it
PLACES_CSV = "places.csv"      # optional. Place names and coordinates, see places_template.csv
OUT_XLSX = "outputs/observations_detailed.xlsx"
OUT_CSV = "outputs/observations_detailed.csv"

YEAR = 2026                    # year of the fieldwork
DATE_MONTHS = ["oct", "nov"]   # months of the fieldwork, to read dates written inside the notes (for example "5 oct")
OBSERVERS = ["Observer1", "Observer2"]   # names or initials used at the start of each note
GENERAL_COLUMN = "General observations"  # column for notes that belong to no place
SLOTS = ["08:00-11:00", "11:00-14:00", "14:00-17:00", "17:00-20:00", "20:00-23:00"]   # time blocks
SLOT_SLACK_MIN = 30        # a written time up to 30 min outside its block keeps the block of the sheet
DROP_NO_INFO = True        # remove entries that only say a building is closed or there is no market
DROP_EMPTY = False         # also remove entries that only say a place is empty
FLAG_DUPLICATES = True     # flag, never delete, near-identical notes pasted in two places of the same row
DUP_THRESHOLD = 0.85
HIGH_COUNT = 15            # people_total at or above this is flagged for review

# People counts used when the text gives no number
VAGUE = {"some": 3, "several": 4, "few": 3, "a few": 3, "a couple of": 2, "couple of": 2,
         "many": 8, "a lot of": 10, "lots of": 10, "a group of": 4, "bare plural": 3, "family": 3}

# Optional. Rename places written in different ways in the sheet. The key is the start of the name (lower case)
PLACE_ALIASES = {}   # example: {"under the metro": "Under the Metro"}

# %% Activity categories
SPORT, PLAY, SOCIAL, PASS, MARKET, EAT, WORK, ORG, OTHER = (
    "Sport & exercise", "Play", "Sitting & socialising", "Passing through", "Market & shopping",
    "Eating & drinking", "Work, service & media", "Organised programme", "Other / unspecified")
ACTIVITIES = [SPORT, PLAY, SOCIAL, PASS, MARKET, EAT, WORK, ORG, OTHER]

# %% Places (optional)
# places.csv columns: sheet_name, name, id, x_rd, y_rd, default_activity (optional)
# - sheet_name: the place as written in the sheet header
# - name: the name you want in the output
# - id, x_rd, y_rd: place number and coordinates in RD New (EPSG:28992). Use another system? Change the Transformer below
# - default_activity: used only when no keyword is found in the text (flagged in review_flag). One of the ACTIVITIES
# Without the file the table has no coordinates and no default activities.
LOCS, PLACE_TO_LOC, PLACE_DEFAULT_ACTIVITY = {}, {}, {}
if os.path.exists(PLACES_CSV):
    _pl = pd.read_csv(PLACES_CSV)
    for _r in _pl.itertuples():
        _key = str(_r.name).lower()
        LOCS[_key] = (int(_r.id), float(_r.x_rd), float(_r.y_rd))
        PLACE_TO_LOC[_r.sheet_name] = _key
        _act = getattr(_r, "default_activity", None)
        if isinstance(_act, str) and _act in ACTIVITIES:
            PLACE_DEFAULT_ACTIVITY[_r.sheet_name] = _act
else:
    print(f"{PLACES_CSV} not found: the output will have no coordinates.")

# %% Load the data
def load_raw():
    if SOURCE == "sheet":
        from google.colab import auth
        auth.authenticate_user()
        import gspread
        from google.auth import default
        gc = gspread.authorize(default()[0])
        sh = gc.open_by_url(SHEET_URL)
        return {ws.title: pd.DataFrame(ws.get_all_values(), dtype=str) for ws in sh.worksheets()}
    path = XLSX_PATH
    if not os.path.exists(path):
        from google.colab import files
        path = next(iter(files.upload()))
    return pd.read_excel(path, sheet_name=None, header=None, dtype=str)

raw = load_raw()
print("Sheets found:", list(raw))

# %% Helpers: places, slots, dates
from openpyxl.utils import get_column_letter

def std_place(name):
    clean = re.sub(r"\s+", " ", name.strip())
    for prefix, canon in PLACE_ALIASES.items():
        if clean.lower().startswith(prefix):
            return canon
    return clean

def std_slot(s):
    m = re.match(r"\s*(\d{1,2}):?\d{0,2}\s*[-–]\s*(\d{1,2})", s)
    return f"{int(m.group(1)):02d}:00-{int(m.group(2)):02d}:00" if m else None

def slot_from_time(hhmm):
    h = int(hhmm[:2]) + int(hhmm[3:]) / 60
    for b in SLOTS:
        if int(b[:2]) <= h < int(b[6:8]):
            return b
    return SLOTS[0] if h < 8 else SLOTS[-1]

def time_in_slot(hhmm, slot):
    t = int(hhmm[:2]) * 60 + int(hhmm[3:])
    return int(slot[:2]) * 60 - SLOT_SLACK_MIN <= t <= int(slot[6:8]) * 60 + SLOT_SLACK_MIN

def parse_day_label(label):
    m = re.search(r"(\d{1,2})-(\d{1,2})", label)
    return pd.Timestamp(YEAR, int(m.group(2)), int(m.group(1))) if m else pd.NaT

def grid_to_cells(df, sheet):
    """One record per non-empty (day, slot, place) cell. Returns [] for sheets without a PLACES header."""
    df = df.fillna("").astype(str)
    hdr = next((i + 1 for i in range(min(10, len(df))) if "PLACES" in [c.strip() for c in df.iloc[i]]), None)
    if hdr is None or hdr >= len(df):
        return []
    place_cols = {j: std_place(h) for j, h in enumerate(df.iloc[hdr]) if j >= 2 and h.strip()}
    cells, day_label = [], None
    for i in range(hdr + 1, len(df)):
        row = df.iloc[i].tolist()
        if row[0].strip():
            day_label = row[0].strip()
        slot = std_slot(row[1]) if len(row) > 1 else None
        if not slot or day_label is None:
            continue
        for j, place in place_cols.items():
            txt = row[j].strip() if j < len(row) else ""
            if txt:
                cells.append(dict(sheet=sheet, row_date=parse_day_label(day_label), sheet_slot=slot, place=place,
                                  source_cell=f"{sheet}!{get_column_letter(j + 1)}{i + 1}", raw=txt))
    return cells

cells = [c for name, df in raw.items() for c in grid_to_cells(df, name)]
print(f"{len(cells)} non-empty cells")

# %% Split every cell into observations (observer + time + original text)
MONTH_FULL = {"jan": "january", "feb": "february", "mar": "march", "apr": "april", "may": "may", "jun": "june",
              "jul": "july", "aug": "august", "sep": "september", "oct": "october", "nov": "november", "dec": "december"}
MONTH_NUM = {m: i + 1 for i, m in enumerate(MONTH_FULL)}
MONTH_RX = "|".join(m + "(?:" + MONTH_FULL[m][3:] + ")?" for m in DATE_MONTHS)
TIME_RE = re.compile(r"(?<![\d:.;])([01]?\d|2[0-3])[:;.]([0-5]\d)(?!\d)")
NAMES = "|".join(sorted(map(re.escape, OBSERVERS), key=len, reverse=True))
OBS_LIST = rf"(?:{NAMES})(?:\s*(?:\+|&|,|and)\s*(?:{NAMES}))*"
MARKER_RE = re.compile(
    rf"(?P<date>\b\d{{1,2}}\s*(?:{MONTH_RX})\b)"
    rf"|(?P<obs_p>\(\s*{OBS_LIST}\s*\))"
    rf"|(?P<obs_c>(?:^|(?<=\s)){OBS_LIST}\s*(?=[:\-–]))"
    rf"|(?P<obs_l>^{OBS_LIST}\s+(?=\d))"
    r"|(?P<time>(?<![\d:])\d{2}:\d{2}(?!\d))", re.I | re.M)
DATE_RE = re.compile(rf"(\d{{1,2}})\s*({MONTH_RX})", re.I)
PROG_RE = re.compile(r"^\s*(\d{2}:\d{2})\s*-\s*(\d{2}:\d{2})\s*-\s*(\S.*)$")

def norm_times(t):
    return TIME_RE.sub(lambda m: f"{int(m.group(1)):02d}:{m.group(2)}", t)

def tidy(t):
    """Keep the original wording. Only remove separators left over from the observer and time markers."""
    t = re.sub(r"^[\s:;\-–—,~+]+", "", t)
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s*\n\s*", "\n", t).strip()
    return t if re.search(r"[A-Za-z]", t) else ""

CANON = {n.lower(): n for n in OBSERVERS}   # keeps the spelling given in OBSERVERS

def norm_obs(s):
    out = []
    for n in re.findall(NAMES, s, re.I):
        n = CANON.get(n.lower(), n.capitalize())
        if n not in out:
            out.append(n)
    return "+".join(out) or "unknown"

def split_segments(text):
    """-> (segments, programme). A segment is one observation: date?, observer, time?, text."""
    text = norm_times(text.replace("\r", ""))
    prog, kept = [], []
    for line in text.split("\n"):
        m = PROG_RE.match(line)
        if m and not re.match(r"\s*(empty|closed)\b", m.group(3), re.I):
            prog.append(dict(start=m.group(1), end=m.group(2), label=m.group(3).strip()))
        else:
            kept.append(line)
    text = "\n".join(kept)

    state = dict(date=None, obs="unknown", time=None)
    segs, last_end, prev = [], 0, None

    def flush(chunk):
        t = tidy(chunk)
        if t:
            segs.append(dict(text_date=state["date"], observer=state["obs"], time=state["time"], text=t))

    for m in MARKER_RE.finditer(text):
        between = text[last_end:m.start()]
        kind = m.lastgroup
        if kind == "time" and prev == "time" and re.fullmatch(r"[\s\-–~]*", between):
            last_end = m.end()      # second time of a range such as 18:30-18:45: keep the first
            continue
        flush(between)
        if kind == "date":
            d = DATE_RE.search(m.group())
            state["date"] = pd.Timestamp(YEAR, MONTH_NUM[d.group(2)[:3].lower()], int(d.group(1)))
            state["time"] = None
        elif kind.startswith("obs"):
            state["obs"], state["time"] = norm_obs(m.group()), None
        else:
            state["time"] = m.group()
        prev, last_end = kind, m.end()
    flush(text[last_end:])
    return segs, prog

# %% Entries that add no information
PEOPLE_HINT = re.compile(r"\b(people|person|ppl|man|men|woman|women|kid|kids|child|children|girl|girls|boy|boys|passing|"
                         r"walking|sitting|standing|inside|outside|playing|cycling)\b")

def no_info_reason(text):
    t = re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", text.lower())).strip()
    words = t.split()
    if DROP_NO_INFO:
        if re.fullmatch(r"(?:there is |there s )?no market(?: today| here| now| going on)?|"
                        r"market (?:is |was )?(?:closed|not (?:here|there|open|today))", t):
            return "no market"
        if len(words) <= 6 and re.search(r"\b(closed|not open)\b", t) and not re.search(r"\d", t) and not PEOPLE_HINT.search(t):
            return "closed"
    if DROP_EMPTY and len(words) <= 7 and re.search(r"\b(empty|nobody|no one|noone|deserted)\b", t) \
            and not re.search(r"\d", t) and not re.search(r"\b(but|except|only|and)\b", t):
        return "empty"
    return None

# %% Count people, split active / passing, who, activity
NUMW = {"a": 1, "an": 1, "one": 1, "another": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
        "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12}
PL = ("men|women|boys|girls|children|kids|teens|teenagers|adults|elders|people|persons|ppl|guys|dads|fathers|moms|"
      "mums|mothers|babies|toddlers|students|workers|cyclists|runners|skaters|golfers|tennissers|players|teachers|"
      "ladies|couples|families|fatbikers|passersby|passerbys|visitors|customers|sellers|neighbours|neighbors|friends|"
      "sons|daughters|brothers|sisters|youngsters|vendors")
SG = ("man|woman|boy|girl|child|kid|teen|teenager|adult|elder|person|guy|dad|father|mom|mum|mother|grandma|grandpa|"
      "grandmother|grandfather|baby|toddler|student|worker|cyclist|runner|skater|golfer|tennisser|player|teacher|"
      "coach|trainer|lady|couple|family|fatbiker|passerby|visitor|customer|seller|neighbour|neighbor|friend|son|"
      "daughter|brother|sister|youngster|gentleman|vendor|referee")
NOUN = rf"(?:[a-z]+-)?(?:{PL}|{SG})"
STOP = (r"(?:of|and|with|in|on|at|for|to|from|by|are|is|was|were|that|who|while|but|per|more|min|mins|minutes|"
        r"hours?|euros?|yrs?|years?|than|the|their|his|her)")
MODS = rf"(?:(?!{STOP}\b)(?![a-z']*ing\b)(?!\d)[\w'-]+\s+){{0,3}}"
WORDQ = r"a lot of|lots of|a couple of|couple of|a few|a group of|an?|one|another|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|some|several|many|few"
P_NUM = re.compile(rf"(?<![\w:.+\-])(?P<q>\d{{1,3}})(?![\d:.])\s+{MODS}(?P<noun>{NOUN})\b", re.I)
P_WORD = re.compile(rf"\b(?P<q>{WORDQ})\s+{MODS}(?P<noun>{NOUN})\b", re.I)
P_NUM_VERB = re.compile(r"(?<![\w:.+\-])(?<!the )(?<!around )(?<!aged )(?<!age )(?<!about )(?P<q>\d{1,3})(?![\d:.])\s+(?=(?:sitting|standing|walking|running|playing|exercising|"
                        r"cycling|watching|talking|chatting|chilling|waiting|training|working|jogging|skating|eating|drinking|"
                        r"smoking|reading|resting)\b)(?P<noun>)", re.I)
P_GROUP = re.compile(rf"\bgroup of\s+(?:about |around |approximately |\+-\s*)?(?P<q>\d{{1,3}})\s+{MODS}(?P<noun>{NOUN})\b", re.I)
P_POSS = re.compile(rf"\b(?:his|her|their)\s+{MODS}(?P<noun>{NOUN})\b", re.I)
P_BARE_START = re.compile(rf"^\s*(?:the\s+)?(?:(?!{STOP}\b)(?![a-z']*ing\b)[\w'-]+\s+){{0,2}}(?P<noun>{NOUN})\b", re.I)
P_BARE_CONJ = re.compile(rf"(?:(?<=\band\s)|(?<=&\s)|(?<=,\s)|(?<=\bwith\s)){MODS}(?P<noun>{NOUN})\b", re.I)
PLURALS = set(PL.split("|"))
CHILD = {"child", "children", "kid", "kids", "boy", "boys", "girl", "girls", "toddler", "toddlers", "baby", "babies",
         "teen", "teens", "teenager", "teenagers", "son", "sons", "daughter", "daughters", "youngster", "youngsters"}

def is_plural(noun):
    return noun.lower().split("-")[-1] in PLURALS

def sentence_mentions(sent):
    found = []
    for pr, rx, kind in [(0, P_GROUP, "num"), (0, P_NUM, "num"), (0, P_NUM_VERB, "num"), (1, P_WORD, "word"), (2, P_POSS, "poss"),
                         (3, P_BARE_START, "bare"), (3, P_BARE_CONJ, "bare")]:
        for m in rx.finditer(sent):
            noun = (m.group("noun").lower().split("-")[-1]) or "people"
            est, explicit = False, True
            if kind == "num":
                n = int(m.group("q"))
            elif kind == "word":
                q = m.group("q").lower()
                if q in VAGUE:
                    n, est, explicit = VAGUE[q], True, False
                else:
                    n = NUMW[q]
            elif kind == "poss":
                n, est = (2, True) if is_plural(noun) else (1, False)
            else:
                if is_plural(noun):
                    n, est, explicit = VAGUE["bare plural"], True, False
                else:
                    n = 1
            if noun in ("couple", "couples"):
                n, est = n * 2, est
            if noun in ("family", "families"):
                n, est = VAGUE["family"], True
            found.append(dict(start=m.start(), end=m.end(), pr=pr, n=n, est=est, explicit=explicit,
                              noun=noun, text=m.group()))
    found.sort(key=lambda d: (d["start"], d["pr"], -(d["end"] - d["start"])))
    is_total = lambda d: re.match(r"\s*(?:in total|in all|total)\b", sent[d["end"]:], re.I)
    if len(found) > 1 and any(is_total(d) for d in found):
        found = [d for d in found if not is_total(d)]      # keep the breakdown, not the summary figure
    kept, last = [], -1
    for d in found:
        if d["start"] >= last:
            kept.append(d)
            last = d["end"]
    # "6 people playing, 4 older adults and 2 adults": later mentions that add up to the first count and carry
    # no activity of their own are a breakdown of it, not extra people
    for i, d in enumerate(kept):
        rest = kept[i + 1:]
        if d["pr"] == 0 and d["n"] >= 3 and len(rest) >= 2 and all(r["explicit"] for r in rest) \
                and sum(r["n"] for r in rest) == d["n"] and classify(sent[rest[0]["start"]:]) is None:
            return kept[:i + 1]
    return kept

SPORT_NOUN = re.compile(r"tennis|basketball|football|soccer|golf|1v1|2v2|boxing", re.I)
LEX = [
    (SPORT, r"tennis\w*|basketball|football|soccer|golf\w*|\b[12]v[12]\b|\bskat(?:ing|eboard\w*|er\w*)\b|\bskates?\b|"
            r"\bjogg\w+|\bjog\b|\brunn(?:ing|er)s?\b|\brun(?:s)?\b|\bran\b|\bex(?:er|cer|cers)[a-z]+|work(?:s|ing)? out|"
            r"workout|pull-?ups?|training|\btrains?\b|calisthenics|\bgym\b|lifting|weights?|\byoga\b|stretch\w*|boxing|"
            r"cardio|(?:using|uses?)\s+(?:the\s+)?(?:\w+\s+){0,2}(?:equipment|machines?|bars|weights?|gym)"),
    (PLAY, r"\bplay(?:s|ing|ed)?\b|\bswings?\b|\bswinging\b|playground|tricycle|\bfountain\b|rollerskat\w*|"
           r"\bgames?\b|\bclimb\w*|\btrick\b|\bskips?\b"),
    (SOCIAL, r"\bsit(?:s|ting)?\b|\bsat\b|\bseated\b|\bchill\w*|\bhang(?:s|ing)?\b|\btalk\w*|\bchat\w*|\bconvers\w*|"
             r"\bgather\w*|\bstand(?:s|ing)?\b|\bwait\w*|\bwatch\w*|\bsmok\w*|\bcalling\b|\bphone\b|\breading\b|"
             r"laptops?|\blean\w*|\brest\w*|\bmeet\w*|\bdanc\w*|\bpictures?\b|\bwhistl\w*"),
    (PASS, r"\bwalk\w*|\bpass\w*|\bcycl\w*|\bbik(?:e|es|ing|ed)\b|\bdriv\w*|\bcross\w*|\bstroll\w*|\bleav\w*|\bleft\b|"
           r"\barriv\w*|\benter\w*|\bhead(?:s|ing)\b|\bcommut\w*|\btravel\w*|\broll\w*|\bmov(?:e|es|ing)\b|\bcoming\b|"
           r"\bgoing\b|\bgoes\b|\bjoin\w*|\bapproach\w*|\bpush\w*|\bskipp\w*"),
    (MARKET, r"\bmarket\b|groceries|grocery|\bshopp\w*|\bbuy\w*|\bbought\b|\bsell\w*|\bstalls?\b|trolley"),
    (EAT, r"\beat\w*|\bate\b|\blunch\b|\bbreakfast\b|\bdinner\b|\bcake\b|oliebollen|food ?(?:truck|cart)|\bdrink\w*|"
          r"\bbeer\b|matcha|latte|coffee|\btea\b|picnic|\bfood\b|\bmeal\b"),
    (WORK, r"deliver\w*|\bclean\w*|municipal|\bworking\b|\bworkers?\b|\bcollect\w*|garbage|\btrash\b|photoshoot|"
           r"\bfilm\w*|graffiti|spray\w*|windscreen|\brenovat\w*|\bconstruction\b"),
    (ORG, r"coach|teachers?|teaching|instruct\w*|supervis\w*|\bguide\b|\bevent\b|workshop|\bclass(?:es)?\b|\blesson|"
          r"\ba meeting\b|\bschool\b|kinder\w+|voedselbank|food ?bank|\bsession\b|crochet"),
    (OTHER, r"\bsleep\w*|\btent\b"),
]
LEX = [(cat, re.compile(rx, re.I)) for cat, rx in LEX]
CHILD_PLAY_VERBS = re.compile(r"run\w*|ran", re.I)

def classify(window, child=False):
    hits = []
    for prio, (cat, rx) in enumerate(LEX):
        hits += [(m.start(), prio, cat, m.group()) for m in rx.finditer(window)]
    if not hits:
        return None
    _, _, cat, kw = sorted(hits)[0]
    if cat == PLAY and SPORT_NOUN.search(window):
        cat = SPORT
    if child and cat == SPORT and CHILD_PLAY_VERBS.fullmatch(kw):
        cat = PLAY
    return cat

EMPTY_RE = re.compile(r"\b(?:empty|nobody|no ?one|noone|deserted)\b", re.I)
CLOSED_RE = re.compile(r"\bclosed\b", re.I)

# Who: gender and age group from the words used. Anything the text does not say stays "undetermined".
MALE = set("man men boy boys guy guys dad dads father fathers grandpa grandfather gentleman son sons brother brothers".split())
FEMALE = set("woman women girl girls mom moms mum mums mother mothers grandma grandmother lady ladies daughter daughters sister sisters".split())
AGE_CHILD = set("boy boys girl girls child children kid kids toddler toddlers baby babies".split())
AGE_TEEN = set("teen teens teenager teenagers youngster youngsters".split())
AGE_OLDER = set("elder elders grandma grandpa grandmother grandfather".split())
AGE_ADULT = set("man men woman women adult adults guy guys dad dads father fathers mom moms mum mums mother mothers "
                "lady ladies gentleman couple couples worker workers teacher teachers coach trainer referee seller "
                "sellers vendor vendors".split())
OLDER_MOD = re.compile(r"\b(older|elderly|old|senior|seniors|retired|pensioners?)\b", re.I)

def who_of(mention_text, noun):
    t = mention_text.lower()
    if noun in MALE or re.search(r"\bmale\b", t):
        gender = "male"
    elif noun in FEMALE or re.search(r"\bfemale\b", t):
        gender = "female"
    else:
        gender = "undetermined"
    if re.search(r"teen", t) or noun in AGE_TEEN:
        age = "teenager"
    elif noun in AGE_CHILD:
        age = "child"
    elif noun in AGE_OLDER or OLDER_MOD.search(t):
        age = "older adult"
    elif noun in AGE_ADULT:
        age = "adult"
    else:
        age = "undetermined"
    return gender, age

def analyse_segment(text, place):
    """-> (mentions, status). Each mention: n, est, noun, activity, activity_source, gender, age."""
    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+|\n+|\s+-\s+", text) if s.strip()]
    per_sent = [(s, sentence_mentions(s)) for s in sents]
    has_explicit = any(m["explicit"] for _, ms in per_sent for m in ms)
    out = []
    for s, ms in per_sent:
        if has_explicit:
            ms = [m for m in ms if m["explicit"]]
        acts = []
        for i, m in enumerate(ms):
            end = ms[i + 1]["start"] if i + 1 < len(ms) else len(s)
            acts.append((classify(s[m["end"]:end], m["noun"] in CHILD), "keyword"))
        for i in range(len(acts) - 2, -1, -1):                       # borrow from the next mention
            if acts[i][0] is None and acts[i + 1][0] is not None:
                acts[i] = (acts[i + 1][0], "neighbour")
        for i in range(1, len(acts)):                                # ...or from the previous one
            if acts[i][0] is None and acts[i - 1][0] is not None:
                acts[i] = (acts[i - 1][0], "neighbour")
        for m, (a, src) in zip(ms, acts):
            if a is None:
                a, src = classify(s, m["noun"] in CHILD), "sentence"
            if a is None:
                a, src = PLACE_DEFAULT_ACTIVITY.get(place, OTHER), "place_default"
            g, ag = who_of(m["text"], m["noun"])
            out.append(dict(n=m["n"], est=m["est"], noun=m["noun"], mention=m["text"], activity=a,
                            activity_source=src, gender=g, age=ag))
    if out:
        status = "people"
    elif CLOSED_RE.search(text):
        status = "closed"
    elif EMPTY_RE.search(text):
        status = "empty"
    else:
        status = "no_person_mentioned"
    return out, status

def for_analysis(t):
    """Text used for counting only (the description column keeps the original)."""
    t = re.sub(r"\([^)]*\)", " ", t)                      # bracketed asides, e.g. "(mainly boys)"
    t = t.replace('"', "").replace("“", "").replace("”", "")
    return re.sub(r"[ \t]+", " ", t).strip()

def summarise(mentions, status):
    act_n = {a: 0 for a in ACTIVITIES}
    gen = {"male": 0, "female": 0, "undetermined": 0}
    age = {"child": 0, "teenager": 0, "adult": 0, "older adult": 0, "undetermined": 0}
    who_parts = {}
    for m in mentions:
        act_n[m["activity"]] += m["n"]
        gen[m["gender"]] += m["n"]
        age[m["age"]] += m["n"]
        who_parts[(m["gender"], m["age"])] = who_parts.get((m["gender"], m["age"]), 0) + m["n"]
    passing = act_n[PASS]
    total = sum(act_n.values())
    active = total - passing
    if total == 0:
        main = {"closed": "Closed", "empty": "Empty"}.get(status, "No people mentioned")
    elif active > 0:
        main = max((a for a in ACTIVITIES if a != PASS), key=lambda a: (act_n[a], -ACTIVITIES.index(a)))
    else:
        main = PASS
    detail = "; ".join(f"{a}: {act_n[a]}" for a in ACTIVITIES if act_n[a])
    who_detail = "; ".join(f"{n} {g}, {a}" for (g, a), n in sorted(who_parts.items(), key=lambda kv: -kv[1]))
    flags = []
    if status == "no_person_mentioned":
        flags.append("no people mentioned")
    if any(m["est"] for m in mentions):
        flags.append("estimated count")
    if any(m["activity_source"] == "place_default" for m in mentions):
        flags.append("activity from place default")
    if total >= HIGH_COUNT:
        flags.append("high count")
    return dict(people_active=active, people_passing=passing, people_total=total,
                count_estimated=any(m["est"] for m in mentions),
                men=gen["male"], women=gen["female"], gender_undetermined=gen["undetermined"],
                children=age["child"], teenagers=age["teenager"], adults=age["adult"],
                older_adults=age["older adult"], age_undetermined=age["undetermined"],
                who_detail=who_detail, activity_main=main, activity_detail=detail,
                status=status, review_flag="; ".join(flags))

# %% Build the table
obs_rows, prog_rows, gen_rows = [], [], []
for c in cells:
    segs, prog = split_segments(c["raw"])
    if c["place"] == GENERAL_COLUMN:
        for s in segs:
            gen_rows.append(dict(sheet=c["sheet"], sheet_date=c["row_date"], sheet_slot=c["sheet_slot"],
                                 observer=s["observer"], observation_time=s["time"], description=s["text"],
                                 source_cell=c["source_cell"]))
        continue
    for p in prog:
        prog_rows.append(dict(sheet=c["sheet"], date=c["row_date"], sheet_slot=c["sheet_slot"], place=c["place"],
                              start=p["start"], end=p["end"], activity=p["label"], source_cell=c["source_cell"]))
    for s in segs:
        date = s["text_date"] if s["text_date"] is not None else c["row_date"]
        slot, changed = c["sheet_slot"], False
        if s["time"] and not time_in_slot(s["time"], c["sheet_slot"]):
            slot, changed = slot_from_time(s["time"]), True
        t = dt.time(int(s["time"][:2]), int(s["time"][3:])) if s["time"] else None
        mentions, status = analyse_segment(for_analysis(s["text"]), c["place"])
        obs_rows.append(dict(
            date=date, slot=slot, observation_time=t, place=c["place"], observer=s["observer"],
            description=s["text"], slot_changed=changed, sheet_slot=c["sheet_slot"],
            date_from_text=s["text_date"] is not None and s["text_date"] != c["row_date"],
            sheet=c["sheet"], row_date=c["row_date"], source_cell=c["source_cell"],
            **summarise(mentions, status)))

obs = pd.DataFrame(obs_rows)
obs["date"] = pd.to_datetime(obs["date"])
obs["week"] = obs["date"].dt.isocalendar().week.astype(int)
obs["weekday"] = obs["date"].dt.day_name()

# remove entries that add no information (kept in the sheet "removed")
obs["removed_reason"] = obs.description.map(no_info_reason)
removed = obs[obs.removed_reason.notna()].copy()
obs = obs[obs.removed_reason.isna()].drop(columns="removed_reason").reset_index(drop=True)

# no written time: use the middle of the slot
mid = {s_: dt.time((int(s_[:2]) + int(s_[6:8])) // 2, 30 if (int(s_[:2]) + int(s_[6:8])) % 2 else 0) for s_ in SLOTS}
obs["time_estimated"] = obs["observation_time"].isna()
obs["observation_time"] = [t_ if t_ is not None and not pd.isna(t_) else mid[sl] for t_, sl in zip(obs["observation_time"], obs["slot"])]
obs["observed_at"] = [pd.Timestamp(d) + pd.Timedelta(hours=t.hour, minutes=t.minute) for d, t in zip(obs["date"], obs["observation_time"])]

# flag (never delete) near-identical text pasted into two place columns of the same row
obs["possible_duplicate"] = False
if FLAG_DUPLICATES:
    norm = lambda t: re.sub(r"[^a-z0-9 ]", "", t.lower())
    for _, grp in obs.groupby(["sheet", "row_date", "sheet_slot"]):
        seen = []
        for idx, r in grp.iterrows():
            t = norm(r.description)
            if len(t) >= 40 and any(p != r.place and difflib.SequenceMatcher(None, t, k).ratio() >= DUP_THRESHOLD
                                    for p, k in seen):
                obs.loc[idx, "possible_duplicate"] = True
            else:
                seen.append((r.place, t))

# coordinates
to_wgs = Transformer.from_crs(28992, 4326, always_xy=True)
loc_key = {p.lower(): v for p, v in PLACE_TO_LOC.items()}
def coords(place):
    name = loc_key.get(place.lower())
    if name is None or name not in LOCS:
        return (np.nan, np.nan, np.nan, np.nan, np.nan)
    lid, x, y = LOCS[name]
    lon, lat = to_wgs.transform(x, y)
    return (lid, x, y, round(lat, 6), round(lon, 6))

obs[["location_id", "x_rd", "y_rd", "lat", "lon"]] = [coords(p) for p in obs.place]

slot_rank = {s: i for i, s in enumerate(SLOTS)}
obs["_slot"] = obs.slot.map(slot_rank)
obs = obs.sort_values(["date", "_slot", "observed_at", "place", "source_cell"], na_position="last").reset_index(drop=True)
obs["obs_id"] = np.arange(1, len(obs) + 1)

cols = ["obs_id", "week", "date", "weekday", "slot", "observation_time", "place", "location_id", "x_rd", "y_rd", "lat", "lon",
        "observer", "description",
        "people_active", "people_passing", "people_total", "count_estimated",
        "men", "women", "gender_undetermined", "children", "teenagers", "adults", "older_adults", "age_undetermined",
        "who_detail", "activity_main", "activity_detail", "status", "review_flag",
        "observed_at", "time_estimated", "slot_changed", "sheet_slot", "date_from_text", "possible_duplicate", "source_cell"]
obs_out = obs[cols].copy()
obs_out["date"] = obs_out["date"].dt.date
obs_out["location_id"] = obs_out["location_id"].astype("Int64")

removed_out = removed[["date", "slot", "place", "observer", "description", "removed_reason", "source_cell"]].copy()
removed_out["date"] = removed_out["date"].dt.date
removed_out = removed_out.rename(columns={"removed_reason": "reason"})
prog_out = pd.DataFrame(prog_rows)
if len(prog_out):
    prog_out["date"] = pd.to_datetime(prog_out["date"]).dt.date
    prog_out["week"] = pd.to_datetime(prog_out["date"]).dt.isocalendar().week.astype(int)
gen_out = pd.DataFrame(gen_rows)
if len(gen_out):
    gen_out["sheet_date"] = pd.to_datetime(gen_out["sheet_date"]).dt.date

# %% Quality report
print(f"Observations: {len(obs_out)} | places: {obs_out.place.nunique()} | weeks: {sorted(obs_out.week.unique())}")
print(f"Removed as no information: {len(removed_out)} {removed_out.reason.value_counts().to_dict()}")
print(f"Time estimated (middle of slot): {int(obs_out.time_estimated.sum())}")
print(f"Possible duplicates (kept, flagged): {int(obs_out.possible_duplicate.sum())}")
print(f"People: active {int(obs_out.people_active.sum())} | passing {int(obs_out.people_passing.sum())} "
      f"(sums over observations, not unique people)")
print(f"Observations with no people mentioned (status != people): {int((obs_out.status != 'people').sum())} "
      f"{obs_out.status.value_counts().to_dict()}")
no_xy = sorted(obs_out.loc[obs_out.lat.isna(), "place"].unique())
print("Places without coordinates (add them in places.csv):", no_xy if no_xy else "none")
print("\nActivity (main) per observation:")
print(obs_out.activity_main.value_counts().to_string())
print("\nFlags:")
print(obs_out.review_flag.str.split("; ").explode().replace("", np.nan).value_counts().to_string())
display_cols = ["obs_id", "date", "slot", "place", "description", "people_active", "people_passing", "who_detail", "activity_main"]
try:
    display(obs_out[display_cols].head(15))
except NameError:
    print(obs_out[display_cols].head(15).to_string())

# %% Write the Excel and csv files
readme = pd.DataFrame([
    ("obs_id", "Running number after sorting by date, slot, time and place."),
    ("week, date, weekday, slot", "From the sheet row. The slot is moved when the written time belongs to another slot."),
    ("observation_time", "Time written in the notes. When the notes give none, the middle of the slot. See time_estimated."),
    ("place", "Standardised place name from the sheet."),
    ("location_id, x_rd, y_rd", "Point from places.csv. RD New (EPSG:28992), metres."),
    ("lat, lon", "The same point in WGS84 (EPSG:4326), for web maps and QGIS."),
    ("observer", "Who wrote the observation. Several names are joined with +."),
    ("description", "Original text. Only the observer tag and the time stamp were taken out."),
    ("people_active", "People using the space: everyone counted who is not just passing through."),
    ("people_passing", "People only passing through (walking, cycling, crossing, driving, leaving, arriving)."),
    ("people_total", "people_active + people_passing. Seen in this observation, not unique people."),
    ("count_estimated", "TRUE when a vague word (some, many, kids) was turned into a number. See VAGUE in the code."),
    ("men, women, gender_undetermined", "People by gender, from words like man, women, boys, girl. Others are undetermined."),
    ("children, teenagers, adults, older_adults, age_undetermined", "People by age group, from words like kids, teenagers, adults, elderly, older. Others are undetermined."),
    ("who_detail", "Each group counted, as 'number gender, age group'."),
    ("activity_main", "Activity with most active people. Passing through if nobody is active. Empty, Closed or No people mentioned otherwise."),
    ("activity_detail", "People per activity in the observation."),
    ("status", "people, empty, closed or no_person_mentioned."),
    ("review_flag", "Reasons to check the row by hand: estimated count, activity from place default, high count, no people mentioned."),
    ("observed_at", "Date and time together, for sorting and time charts."),
    ("time_estimated, slot_changed, sheet_slot, date_from_text, possible_duplicate, source_cell", "Helper columns, same as in the earlier export."),
    ("sheet \"removed\"", "Entries taken out because they add no information (closed building, no market)."),
], columns=["column", "meaning"])

WIDTHS = {"obs_id": 8, "week": 7, "date": 12, "weekday": 11, "slot": 13, "observation_time": 11, "place": 22,
          "location_id": 11, "x_rd": 11, "y_rd": 11, "lat": 10, "lon": 10, "observer": 14, "description": 90,
          "who_detail": 40, "activity_main": 22, "activity_detail": 45, "review_flag": 36, "observed_at": 17,
          "reason": 12, "source_cell": 14}
WRAP = ("description", "who_detail", "activity_detail", "review_flag")

def style(ws, df, wrap_cols=WRAP, time_cols=("observation_time",)):
    from openpyxl.styles import Font, Alignment, PatternFill
    for cell_ in ws[1]:
        cell_.font = Font(bold=True)
        cell_.fill = PatternFill("solid", fgColor="E8E8E8")
        cell_.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for j, name in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(j)].width = WIDTHS.get(name, 14)
        for row in ws.iter_rows(min_row=2, min_col=j, max_col=j):
            for c_ in row:
                c_.alignment = Alignment(vertical="top", wrap_text=name in wrap_cols)
                if name in time_cols:
                    c_.number_format = "hh:mm"

with pd.ExcelWriter(OUT_XLSX, engine="openpyxl", datetime_format="yyyy-mm-dd hh:mm", date_format="yyyy-mm-dd") as xw:
    obs_out.to_excel(xw, sheet_name="observations", index=False)
    style(xw.sheets["observations"], obs_out)
    if len(removed_out):
        removed_out.to_excel(xw, sheet_name="removed", index=False)
        style(xw.sheets["removed"], removed_out, time_cols=())
    if len(prog_out):
        prog_out.to_excel(xw, sheet_name="programme", index=False)
        style(xw.sheets["programme"], prog_out, wrap_cols=(), time_cols=())
    if len(gen_out):
        gen_out.to_excel(xw, sheet_name="general_observations", index=False)
        style(xw.sheets["general_observations"], gen_out, time_cols=())
    readme.to_excel(xw, sheet_name="readme", index=False)
    xw.sheets["readme"].column_dimensions["A"].width = 40
    xw.sheets["readme"].column_dimensions["B"].width = 120
obs_out.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")
print("Saved", OUT_XLSX, "and", OUT_CSV)

# %% Download (Colab)
try:
    from google.colab import files
    files.download(OUT_XLSX)
    files.download(OUT_CSV)
except Exception as e:
    print("Not in Colab, the files are in outputs/ |", e)
