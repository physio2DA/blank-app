import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


HEADER_FILL = PatternFill(start_color="FFDDEBF7", end_color="FFDDEBF7", fill_type="solid")
REQUIRED_FILL = PatternFill(start_color="FFFFF2CC", end_color="FFFFF2CC", fill_type="solid")
BORDER_THIN = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))


def set_header(ws, headers, required_indices=None, column_widths=None):
    if required_indices is None:
        required_indices = set()
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_THIN
        if column_widths and col_idx <= len(column_widths):
            ws.column_dimensions[get_column_letter(col_idx)].width = column_widths[col_idx - 1]
        # Shade required columns in the second row as hint
        if (col_idx - 1) in required_indices:
            ws.cell(row=2, column=col_idx).fill = REQUIRED_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def add_list_to_lookups(ws, start_col, title, items):
    col_letter = get_column_letter(start_col)
    ws[f"{col_letter}1"] = title
    ws[f"{col_letter}1"].font = Font(bold=True)
    ws[f"{col_letter}1"].fill = HEADER_FILL
    for i, item in enumerate(items, start=2):
        ws[f"{col_letter}{i}"] = item
    return f"Lookups!${col_letter}$2:${col_letter}${len(items) + 1}"


def add_validation_list(ws, dv_range, formula):
    dv = DataValidation(type="list", formula1=f"={formula}", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(dv_range)


def add_decimal_validation(ws, dv_range, minimum, maximum):
    dv = DataValidation(type="decimal", operator="between", formula1=str(minimum), formula2=str(maximum), allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(dv_range)


def build_workbook():
    wb = Workbook()
    # Remove default sheet
    default = wb.active
    wb.remove(default)

    # Sheets
    readme = wb.create_sheet("Readme", 0)
    lookups = wb.create_sheet("Lookups", 1)
    injury = wb.create_sheet("Injury Log", 2)
    match_exp = wb.create_sheet("Match Exposure", 3)
    train_exp = wb.create_sheet("Training Exposure", 4)
    metrics = wb.create_sheet("Metrics", 5)

    # Populate Readme
    readme_instructions = [
        "ICC-aligned Injury Surveillance Workbook (Cricket)",
        "", 
        "Sheets:",
        "- Injury Log: Record each injury/illness event (time-loss and non–time-loss).",
        "- Match Exposure: Record match exposure per player (hours, balls/overs, etc.).",
        "- Training Exposure: Record training exposure per player (minutes, balls, sRPE).",
        "- Lookups: Controlled vocabularies for dropdowns (do not delete).",
        "- Metrics: Input date range and squad size to calculate key indicators.",
        "",
        "Key ICC indicators:",
        "- Match injury incidence: number of match time-loss injuries per 10,000 player-hours.",
        "- Injury prevalence: percentage of squad unavailable due to injury (approximation provided).",
        "- Injury burden: total days lost per 1,000 player-days (template provided).",
        "",
        "Required fields in Injury Log are highlighted in pale yellow on row 2.",
        "Use consistent Player IDs across sheets.",
    ]
    for r, text in enumerate(readme_instructions, start=1):
        readme.cell(row=r, column=1, value=text)
    readme.column_dimensions['A'].width = 120

    # Lookups data
    lookup_defs = {
        "Yes/No": ["Yes", "No"],
        "Sex": ["Male", "Female"],
        "Match Type": ["Test", "ODI", "T20I", "First-class", "List A", "T20 Domestic", "Warm-up", "Other"],
        "Competition Level": ["International", "Domestic", "Club", "Youth", "Other"],
        "Session": ["Match", "Training", "Other"],
        "Activity": ["Batting", "Bowling", "Fielding", "Wicketkeeping", "Running", "S&C", "Other"],
        "Role": ["Batter", "Bowler", "All-rounder", "Wicketkeeper", "Unknown"],
        "Fielding Position": [
            "Slip", "Gully", "Point", "Cover", "Mid-off", "Mid-on", "Midwicket", "Square leg", "Fine leg", "Third man",
            "Long on", "Long off", "Deep cover", "Deep midwicket", "Boundary", "Inner ring", "Wicketkeeper", "Other"
        ],
        "Mechanism": ["Non-contact", "Overuse", "Contact – ball", "Contact – ground", "Contact – player", "Other"],
        "Body Region": [
            "Head/Face", "Neck", "Shoulder", "Upper arm", "Elbow", "Forearm", "Wrist", "Hand/Fingers", "Chest/Ribs",
            "Thoracic spine", "Lumbar spine", "Abdomen", "Hip/Groin", "Buttock", "Thigh – anterior", "Thigh – posterior",
            "Knee", "Lower leg", "Ankle", "Foot/Toes", "Systemic (illness)", "Other"
        ],
        "Side": ["Left", "Right", "Bilateral", "Central", "N/A"],
        "Injury Type": [
            "Muscle strain", "Ligament sprain", "Tendon injury", "Stress fracture", "Fracture", "Dislocation/Subluxation",
            "Contusion", "Laceration", "Concussion", "Illness", "Other"
        ],
        "New/Recurrent": ["New", "Recurrent"],
        "Onset": ["Sudden", "Gradual", "Insidious"],
        "Medical Attention": ["None", "Physio", "Doctor", "Specialist", "Surgery"],
        "Imaging": ["None", "X-ray", "Ultrasound", "MRI", "CT"],
        "Treatment": ["Rest/Load mod.", "Medication", "Injection", "Surgery", "Rehab", "Other"],
        "Outcome": ["Resolved", "Ongoing", "Retired", "Unknown"],
        "Session Type": ["Skills", "Bowling", "Batting", "Fielding", "S&C", "Recovery", "Rehab", "Other"],
    }

    col = 1
    list_refs = {}
    for title, items in lookup_defs.items():
        ref = add_list_to_lookups(lookups, col, title, items)
        list_refs[title] = ref
        lookups.column_dimensions[get_column_letter(col)].width = max(15, max((len(x) for x in items), default=0))
        col += 1

    # Injury Log
    injury_headers = [
        "Injury ID (auto)",
        "Player ID",
        "Player Name",
        "Team",
        "Season",
        "Date of Injury",
        "Session",
        "Match Type",
        "Competition Level",
        "Occurred In Match?",
        "Activity At Injury",
        "Role",
        "Fielding Position",
        "Mechanism",
        "Body Region",
        "Side",
        "Injury Type",
        "Diagnosis (free text)",
        "New or Recurrent",
        "Onset",
        "Medical Attention",
        "Imaging",
        "Treatment",
        "Date First Medical Assessment",
        "Time-loss Start Date",
        "Return to Full Training Date",
        "Return to Match Date",
        "Days Lost (auto)",
        "Matches Missed",
        "Is Concussion?",
        "Outcome Status",
        "Notes",
        "Time-loss injury? (auto)",
    ]
    injury_widths = [18, 14, 18, 16, 10, 14, 12, 14, 16, 16, 18, 12, 16, 16, 16, 10, 14, 24, 16, 10, 16, 12, 12, 18, 16, 20, 18, 14, 14, 14, 16, 14]
    required_cols = {1, 5, 6, 9, 10, 13, 14, 15, 16, 18}  # zero-based indices: Player ID, Date of Injury, Session, Occurred In Match?, Activity, Body Region, Side, Injury Type, New/Recurrent
    set_header(injury, injury_headers, required_cols, injury_widths)

    # Data validations for Injury Log (apply to rows 2..1001)
    max_rows = 1000
    def rng(col_letter):
        return f"{col_letter}2:{col_letter}{max_rows+1}"

    add_validation_list(injury, rng("G"), list_refs["Session"])                # Session
    add_validation_list(injury, rng("H"), list_refs["Match Type"])             # Match Type
    add_validation_list(injury, rng("I"), list_refs["Competition Level"])      # Competition Level
    add_validation_list(injury, rng("J"), list_refs["Yes/No"])                 # Occurred In Match
    add_validation_list(injury, rng("K"), list_refs["Activity"])               # Activity at injury
    add_validation_list(injury, rng("L"), list_refs["Role"])                   # Role
    add_validation_list(injury, rng("M"), list_refs["Fielding Position"])      # Fielding position
    add_validation_list(injury, rng("N"), list_refs["Mechanism"])              # Mechanism
    add_validation_list(injury, rng("O"), list_refs["Body Region"])            # Body region
    add_validation_list(injury, rng("P"), list_refs["Side"])                   # Side
    add_validation_list(injury, rng("Q"), list_refs["Injury Type"])            # Injury type
    add_validation_list(injury, rng("S"), list_refs["New/Recurrent"])          # New or Recurrent
    add_validation_list(injury, rng("T"), list_refs["Onset"])                  # Onset
    add_validation_list(injury, rng("U"), list_refs["Medical Attention"])      # Medical attention
    add_validation_list(injury, rng("V"), list_refs["Imaging"])                # Imaging
    add_validation_list(injury, rng("W"), list_refs["Treatment"])              # Treatment
    add_validation_list(injury, rng("AD"), list_refs["Yes/No"])                # Is Concussion
    add_validation_list(injury, rng("AE"), list_refs["Outcome"])               # Outcome

    # Pre-fill formulas for Injury Log
    for r in range(2, max_rows + 2):
        # Injury ID: yyyymmdd-PlayerID
        injury.cell(row=r, column=1, value=f"=IF(AND(B{r}<>\"\",F{r}<>\"\"),TEXT(F{r},\"yyyymmdd\")&\"-\"&B{r},\"\")")
        # Days Lost: based on Time-loss Start (Y) and Return to Match (AA)
        injury.cell(row=r, column=28, value=(
            f"=IF(Y{r}=\"\",\"\",IF(AA{r}=\"\",TODAY()-Y{r}+1,AA{r}-Y{r}+1))"
        ))
        # Time-loss injury? (auto): Yes if Days Lost > 0
        injury.cell(row=r, column=33, value=f"=IF(AB{r}>0,\"Yes\",\"No\")")

    # Match Exposure
    match_headers = [
        "Date",
        "Season",
        "Team",
        "Player ID",
        "Player Name",
        "Match Type",
        "Competition Level",
        "Opponent",
        "Venue",
        "Played?",
        "Match Hours",
        "Player Hours (auto)",
        "Batting Balls Faced",
        "Batting Minutes",
        "Bowling Overs",
        "Bowling Balls",
        "Bowling Spells",
        "Fielding Position Majority",
        "Wicketkeeper Overs",
        "Comments",
    ]
    match_widths = [14, 10, 16, 14, 18, 14, 16, 16, 16, 10, 12, 16, 16, 14, 14, 14, 14, 20, 16, 24]
    set_header(match_exp, match_headers, set(), match_widths)

    # Validations
    def mrng(col_letter):
        return f"{col_letter}2:{col_letter}{max_rows+1}"

    add_validation_list(match_exp, mrng("F"), list_refs["Match Type"])           # Match Type
    add_validation_list(match_exp, mrng("G"), list_refs["Competition Level"])    # Level
    add_validation_list(match_exp, mrng("J"), list_refs["Yes/No"])               # Played
    add_validation_list(match_exp, mrng("R"), list_refs["Fielding Position"])    # Fielding position majority

    # Pre-fill formulas
    for r in range(2, max_rows + 2):
        # Player Hours = Match Hours if Played = Yes, else 0
        match_exp.cell(row=r, column=12, value=f"=IF(J{r}=\"Yes\",K{r},0)")
        # Bowling Balls = Overs * 6 (approx.)
        match_exp.cell(row=r, column=16, value=f"=IF(O{r}=\"\",\"\",ROUND(O{r}*6,0))")

    # Training Exposure
    train_headers = [
        "Date",
        "Season",
        "Team",
        "Player ID",
        "Player Name",
        "Session Type",
        "Duration (min)",
        "Bowling Balls",
        "Batting Balls",
        "Fielding Catches",
        "RPE (0-10)",
        "sRPE (auto)",
        "Comments",
    ]
    train_widths = [14, 10, 16, 14, 18, 16, 14, 14, 14, 16, 12, 12, 24]
    set_header(train_exp, train_headers, set(), train_widths)

    def trng(col_letter):
        return f"{col_letter}2:{col_letter}{max_rows+1}"

    add_validation_list(train_exp, trng("F"), list_refs["Session Type"])  # Session type
    add_decimal_validation(train_exp, trng("K"), 0, 10)                    # RPE 0-10

    for r in range(2, max_rows + 2):
        train_exp.cell(row=r, column=12, value=f"=IF(AND(G{r}<>\"\",K{r}<>\"\"),G{r}*K{r},\"\")")

    # Metrics sheet
    metrics_headers = [
        ("A1", "Inputs"), ("A2", "Start Date"), ("A3", "End Date"), ("A4", "Squad Size"), ("A5", "Team (optional)"),
        ("A7", "Outputs"),
        ("A8", "Match time-loss injuries"),
        ("A9", "Total match player-hours"),
        ("A10", "Match injury incidence (per 10,000 player-hours)"),
        ("A12", "Total days lost in range (approx.)"),
        ("A13", "Injury prevalence (%) approx.: days lost / (squad * days) * 100"),
    ]
    for addr, text in metrics_headers:
        cell = metrics[addr]
        cell.value = text
        if addr.endswith("1") or addr.endswith("7"):
            cell.font = Font(bold=True)

    # Basic formulas (limit ranges to first 1000 rows for performance)
    metrics["B2"] = ""  # Start Date
    metrics["B3"] = ""  # End Date
    metrics["B4"] = 15   # Default squad size
    metrics["B5"] = ""   # Team filter (optional)

    # Helper named ranges are not strictly necessary; use direct ranges
    # Match time-loss injuries (Occurred in match = Yes and Time-loss injury? = Yes and Time-loss start in range)
    metrics["B8"] = (
        "=SUMPRODUCT(--('Injury Log'!J2:J1001=\"Yes\"),--('Injury Log'!AG2:AG1001=\"Yes\"),"
        "--('Injury Log'!Y2:Y1001>=B2),--('Injury Log'!Y2:Y1001<=B3),"
        "IF(B5=\"\",1,--('Injury Log'!D2:D1001=B5)))"
    )

    # Total match player-hours in range
    metrics["B9"] = (
        "=SUMIFS('Match Exposure'!L2:L1001,'Match Exposure'!A2:A1001,\">=""&B2,'Match Exposure'!A2:A1001,\"<=""&B3)"
        ")"
    )

    # Match injury incidence per 10,000 player-hours
    metrics["B10"] = "=IF(B9=0,\"\",B8/B9*10000)"

    # Approximate total days lost in range using overlap between [Start, End] and [Y, AA]
    metrics["B12"] = (
        "=SUMPRODUCT("
        "--('Injury Log'!Y2:Y1001<>\"\"),"
        "--(MAX('Injury Log'!Y2:Y1001,B2)<=MIN(IF('Injury Log'!AA2:AA1001<>\"\" ,'Injury Log'!AA2:AA1001,TODAY()),B3)),"
        "MIN(IF('Injury Log'!AA2:AA1001<>\"\" ,'Injury Log'!AA2:AA1001,TODAY()),B3)-MAX('Injury Log'!Y2:Y1001,B2)+1,"
        "IF(B5=\"\",1,--('Injury Log'!D2:D1001=B5))"
        ")"
    )

    # Prevalence %
    metrics["B13"] = (
        "=IF(OR(B4=0,B2=\"\",B3=\"\"),\"\",B12/((B3-B2+1)*B4)*100)"
    )

    metrics.column_dimensions['A'].width = 54
    metrics.column_dimensions['B'].width = 32

    # Final touches: default row heights
    for ws in [injury, match_exp, train_exp]:
        ws.row_dimensions[1].height = 30

    return wb


def main():
    wb = build_workbook()
    out_path = os.environ.get("OUTPUT_XLSX", "/workspace/icc_cricket_injury_surveillance.xlsx")
    wb.save(out_path)
    print(f"Workbook created: {out_path}")


if __name__ == "__main__":
    main()