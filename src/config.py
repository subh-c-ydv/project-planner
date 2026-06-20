import os
import csv
from datetime import date, timedelta

CONFIG_PATH = os.path.join("inputs", "project_config.txt")
FEATURES_PATH = os.path.join("inputs", "features.csv")
TEAM_CALENDAR_PATH = os.path.join("inputs", "team_calendar.csv")


def parse_config(path):
    config = {}
    with open(path) as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            key, _, value = line.partition("=")
            config[key.strip()] = value.strip()
    return config


def load_features(path):
    features = []
    with open(path) as f:
        reader = csv.DictReader(f)
        for row in reader:
            row["estimate"] = int(float(row["estimate"]))
            row["priority"] = int(float(row["priority"]))
            row["completion_pct"] = int(float(row["completion_pct"]))
            features.append(row)
    return features


def load_team_calendar(path):
    calendar = {}
    with open(path) as f:
        reader = csv.DictReader(f)
        for row in reader:
            calendar[row["sprint"]] = int(row["availability_pct"]) / 100
    return calendar


def _sprint_name(start_date, end_date):
    w_start = start_date.isocalendar()[1]
    w_end = end_date.isocalendar()[1]
    return f"SprintW{w_start:02d}{w_end:02d}"


_cfg = parse_config(CONFIG_PATH)

# ── Team Settings ─────────────────────────────────────────────
VELOCITY = int(_cfg["VELOCITY"])
TEAM_NAME = _cfg["TEAM_NAME"]
PROJECT_NAME = _cfg["PROJECT_NAME"]
TEAM_SIZE = float(_cfg["TEAM_SIZE"])

# ── Project Timeline ──────────────────────────────────────────
_project_start = date(*(int(x) for x in reversed(_cfg["PROJECT_START"].split("-"))))
_length = int(_cfg["SPRINT_LENGTH_DAYS"])

_cal_start = date(2026, 1, 5)
_cal_end = date(2026, 12, 31)
_count = (_cal_end - _cal_start).days // _length

SPRINTS = [
    {
        "name": _sprint_name(
            _cal_start + timedelta(days=i * _length),
            _cal_start + timedelta(days=(i + 1) * _length - 1)
        ),
        "start": _cal_start + timedelta(days=i * _length),
        "end": _cal_start + timedelta(days=(i + 1) * _length - 1),
    }
    for i in range(_count)
]

PROJECT_START_SPRINT = next(
    (s["name"] for s in SPRINTS if s["start"] >= _project_start),
    SPRINTS[0]["name"]
)

# ── Team Calendar ─────────────────────────────────────────────
TEAM_CALENDAR = load_team_calendar(TEAM_CALENDAR_PATH)

SPRINT_CAPACITY = {
    s["name"]: VELOCITY * TEAM_CALENDAR.get(s["name"], 1.0)
    for s in SPRINTS
}

# ── Features ──────────────────────────────────────────────────
FEATURES = load_features(FEATURES_PATH)

# ── Output ────────────────────────────────────────────────────
OUTPUT_DIR = "outputs"
OUTPUT_FILENAME = f"Project_HLE_And_Plan_{TEAM_NAME.replace(' ', '_')}_{PROJECT_NAME.replace(' ', '_')}.xlsx"