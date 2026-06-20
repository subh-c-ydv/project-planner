import os
from openpyxl import Workbook

from src.config import OUTPUT_DIR, OUTPUT_FILENAME, SPRINTS, FEATURES, VELOCITY, TEAM_NAME, PROJECT_NAME
from src.dashboard import build_dashboard
from src.project_plan import build_project_plan
from src.risk_log import build_risk_log


def main():
    print(f"\n🚀 Project Planner — {TEAM_NAME} — {PROJECT_NAME}")
    print(f"   Sprints : {len(SPRINTS)}")
    print(f"   Features: {len(FEATURES)}")
    print(f"   Velocity: {VELOCITY} pts/sprint\n")

    wb = Workbook()
    wb.remove(wb.active)

    print("   Building Summary Dashboard...")
    build_dashboard(wb)

    print("   Building Project Plan...")
    build_project_plan(wb)

    print("   Building Risk Log...")
    build_risk_log(wb)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    output_path = os.path.join(OUTPUT_DIR, OUTPUT_FILENAME)
    wb.save(output_path)

    print(f"\n✅ Done — saved to {output_path}\n")


if __name__ == "__main__":
    main()