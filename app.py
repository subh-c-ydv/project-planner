import streamlit as st
import pandas as pd
import os
from datetime import date, timedelta

st.set_page_config(
    page_title="Project Planner",
    page_icon="📋",
    layout="wide"
)

# ── Helpers ───────────────────────────────────────────────────
def generate_sprints(sprint_length):
    sprints = []
    cal_start = date(2026, 1, 5)
    cal_end = date(2026, 12, 31)
    current = cal_start
    while current < cal_end:
        end = current + timedelta(days=sprint_length - 1)
        if end > cal_end:
            break
        w_start = current.isocalendar()[1]
        w_end = end.isocalendar()[1]
        sprints.append({
            "sprint": f"SprintW{w_start:02d}{w_end:02d}",
            "availability_pct": 100
        })
        current = end + timedelta(days=1)
    return sprints


def save_config(config):
    lines = [
        "# Team Settings",
        f"VELOCITY = {config['velocity']}",
        f"TEAM_NAME = {config['team_name']}",
        f"PROJECT_NAME = {config['project_name']}",
        f"TEAM_SIZE = {config['team_size']}",
        "",
        "# Project Timeline",
        f"PROJECT_START = {config['project_start']}",
        f"SPRINT_LENGTH_DAYS = {config['sprint_length']}",
        "",
        "# Output",
    ]
    with open(os.path.join("inputs", "project_config.txt"), "w") as f:
        f.write("\n".join(lines))


def save_features(df):
    df.to_csv(os.path.join("inputs", "features.csv"), index=False)


def save_team_calendar(df):
    df[["sprint", "availability_pct"]].to_csv(
        os.path.join("inputs", "team_calendar.csv"), index=False
    )


def load_config():
    config = {
        "team_name": "My Team",
        "project_name": "My Project",
        "velocity": 60,
        "team_size": 7.5,
        "project_start": "27-04-2026",
        "sprint_length": 14,
    }
    path = os.path.join("inputs", "project_config.txt")
    if os.path.exists(path):
        with open(path) as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                key, _, value = line.partition("=")
                key, value = key.strip(), value.strip()
                if key == "TEAM_NAME":            config["team_name"] = value
                elif key == "PROJECT_NAME":       config["project_name"] = value
                elif key == "VELOCITY":           config["velocity"] = int(value)
                elif key == "TEAM_SIZE":          config["team_size"] = float(value)
                elif key == "PROJECT_START":      config["project_start"] = value
                elif key == "SPRINT_LENGTH_DAYS": config["sprint_length"] = int(value)
    return config


def load_features():
    path = os.path.join("inputs", "features.csv")
    if os.path.exists(path):
        df = pd.read_csv(path, dtype={"id": str})
        df["completion_pct"] = df["completion_pct"].fillna(0).astype(int)
        df["estimate"] = df["estimate"].fillna(0).astype(int)
        df["priority"] = df["priority"].fillna(1).astype(int)
        return df
    return pd.DataFrame(columns=["id", "name", "estimate", "priority", "completion_pct"])


def load_team_calendar():
    path = os.path.join("inputs", "team_calendar.csv")
    if os.path.exists(path):
        df = pd.read_csv(path, dtype={"sprint": str})
        df["availability_pct"] = df["availability_pct"].fillna(100).astype(int)
        return df
    return pd.DataFrame(columns=["sprint", "availability_pct"])


def run_generator():
    import importlib
    import src.config as cfg_module
    importlib.reload(cfg_module)

    import src.dashboard as dash_module
    importlib.reload(dash_module)

    import src.project_plan as plan_module
    importlib.reload(plan_module)

    from openpyxl import Workbook
    from src.config import OUTPUT_DIR, OUTPUT_FILENAME
    from src.dashboard import build_dashboard
    from src.project_plan import build_project_plan
    from src.risk_log import build_risk_log

    wb = Workbook()
    wb.remove(wb.active)
    build_dashboard(wb)
    build_project_plan(wb)
    build_risk_log(wb)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILENAME)
    wb.save(output_path)

    with open(output_path, "rb") as f:
        return f.read(), OUTPUT_FILENAME


# ── Load data ─────────────────────────────────────────────────
config = load_config()
features_df = load_features()
calendar_df = load_team_calendar()

# ── Sidebar ───────────────────────────────────────────────────
with st.sidebar:
    st.title("📋 Project Config")
    st.markdown("---")

    team_name = st.text_input("Team Name", value=config["team_name"])
    project_name = st.text_input("Project Name", value=config["project_name"])
    velocity = st.number_input(
        "Velocity (pts/sprint)",
        min_value=1, max_value=500,
        value=config["velocity"]
    )
    team_size = st.number_input(
        "Team Size",
        min_value=0.5, max_value=50.0,
        value=config["team_size"],
        step=0.5
    )
    sprint_length = st.number_input(
        "Sprint Length (days)",
        min_value=7, max_value=28,
        value=config["sprint_length"]
    )

    try:
        d, m, y = config["project_start"].split("-")
        default_start = date(int(y), int(m), int(d))
    except Exception:
        default_start = date(2026, 4, 27)

    project_start = st.date_input(
        "Project Start Date",
        value=default_start,
        format="DD/MM/YYYY"
    )

    st.markdown("---")
    st.caption(f"Team size: {team_size}")
    st.caption(f"Sprint length: {sprint_length} days")
    st.caption(f"Project start: {project_start.strftime('%d-%m-%Y')}")
    st.caption("P1 & P2 = Active work")
    st.caption("P3+ = Slow burner")
    st.markdown("---")

    if st.button("💾  Save Config", use_container_width=True):
        save_config({
            "team_name": team_name,
            "project_name": project_name,
            "velocity": velocity,
            "team_size": team_size,
            "sprint_length": sprint_length,
            "project_start": project_start.strftime("%d-%m-%Y"),
        })
        st.success("Config saved.")

# ── Main ──────────────────────────────────────────────────────
st.title(f"{project_name} — {team_name}")
st.markdown("---")

tab1, tab2 = st.tabs(["📦  Features", "📅  Team Calendar"])

# ── Tab 1: Features ───────────────────────────────────────────
with tab1:
    st.subheader("Feature Backlog")
    st.caption(
        "ID is locked. P1 & P2 = active work driven to completion. "
        "P3+ = slow burner, gets leftover capacity."
    )

    edited_features = st.data_editor(
        features_df,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "id": st.column_config.TextColumn(
                "ID", width="small", disabled=True
            ),
            "name": st.column_config.TextColumn(
                "Feature Name", width="large"
            ),
            "estimate": st.column_config.NumberColumn(
                "Estimate (pts)", min_value=0, width="small"
            ),
            "priority": st.column_config.NumberColumn(
                "Priority", min_value=1, width="small"
            ),
            "completion_pct": st.column_config.NumberColumn(
                "Completion %", min_value=0, max_value=100, width="small"
            ),
        },
        hide_index=True,
    )

    col_a, _ = st.columns([1, 5])
    with col_a:
        if st.button("💾  Save Features", use_container_width=True):
            save_features(edited_features)
            st.success("Features saved.")

# ── Tab 2: Team Calendar ──────────────────────────────────────
with tab2:
    st.subheader("Team Calendar")
    st.caption(
        "Availability % per sprint. 100 = full capacity. "
        "Reduce for holidays, leave, or part-time sprints."
    )

    if calendar_df.empty:
        generated = generate_sprints(config["sprint_length"])
        calendar_df = pd.DataFrame(generated)[["sprint", "availability_pct"]]

    edited_calendar = st.data_editor(
        calendar_df[["sprint", "availability_pct"]],
        num_rows="fixed",
        use_container_width=True,
        column_config={
            "sprint": st.column_config.TextColumn(
                "Sprint", disabled=True, width="medium"
            ),
            "availability_pct": st.column_config.NumberColumn(
                "Availability %", min_value=0, max_value=100, width="small"
            ),
        },
        hide_index=True,
    )

    col_c, _ = st.columns([1, 5])
    with col_c:
        if st.button("💾  Save Team Calendar", use_container_width=True):
            save_team_calendar(edited_calendar)
            st.success("Team calendar saved.")

# ── Generate ──────────────────────────────────────────────────
st.markdown("---")
st.subheader("Generate")
st.caption("Save all inputs above before generating.")

col1, col2, col3 = st.columns([1, 1, 4])
with col1:
    generate = st.button(
        "⚙️  Generate Excel",
        type="primary",
        use_container_width=True
    )

if generate:
    with st.spinner("Building your project plan..."):
        try:
            file_bytes, filename = run_generator()
            st.success(f"✅ Generated — {filename}")
            with col2:
                st.download_button(
                    label="📥  Download",
                    data=file_bytes,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        except Exception as e:
            st.error(f"❌ Error: {e}")
            st.exception(e)