# Project Planner

A Python-based project planning tool that generates a multi-tab Excel spreadsheet — Microsoft Project super-lite.

## What it generates

- **Summary Dashboard** — feature completion table, completion % bar chart, cumulative burnup line chart
- **Project Plan** — Gantt-style view with sprint columns, month headers, and delivery blocks
- **Risk Log** — probability × impact scoring with live RAG conditional formatting

## Inputs

All inputs live outside the repo in the `inputs/` folder:

- `project_config.txt` — team name, project name, velocity, sprint length, project start date
- `features.csv` — backlog: id, name, estimate, priority, completion_pct
- `team_calendar.csv` — sprint-by-sprint availability %

## Setup

```bash
pip3 install openpyxl
```

## Usage

```bash
python3 main.py
```

Output lands in `outputs/Project_HLE_And_Plan_TeamName_ProjectName.xlsx`

## Stack

- Python 3.9+
- openpyxl

## Licence

This project is released under the [MIT Licence](LICENSE).
