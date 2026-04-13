from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter
import os
from pathlib import Path
import sys

# ---------------- CONFIG ----------------
#INPUT_XLSX = r"C:\Users\t0355pb\Documents\Validation\J4U - 516\HeadLamp\TechinalSheet,VF,SSD,SupportingDocs\DID Extract xlsx.xlsx"
#OUTPUT_XLSX = INPUT_XLSX
# ---------------------------------------

CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrapText=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrapText=True)

def safe(val):
    return "" if val is None else str(val).strip()

def read_preconditions(ws):
    return {
        "env": safe(ws["B3"].value),
        "trace": safe(ws["B4"].value),
        "mode": safe(ws["B5"].value),
        "init_step": safe(ws["B7"].value) or "Initialization",
        "init_exp": safe(ws["C7"].value) or "Initialization successful",
        "cleanup_step": safe(ws["B8"].value) or "Clean up",
        "cleanup_exp": safe(ws["C8"].value) or "Clean up successful",
    }

def detect_sessions(ws):
    """
    Detect sessions dynamically from header row starting at column D
    """
    sessions = []
    col = 4  # Column D
    while True:
        name = safe(ws.cell(row=1, column=col).value)
        if not name:
            break
        sessions.append((name, col))
        col += 1
    return sessions

def find_session_req_resp(ws, session_name):
    """
    Find request & response for a session from Service/Job column
    """
    for r in range(2, ws.max_row + 1):
        if safe(ws.cell(r, 1).value) == session_name:
            return (
                safe(ws.cell(r, 2).value),  # Request
                safe(ws.cell(r, 3).value),  # Response
            )
    return None, None

def recreate_sheet(wb, name):
    if name in wb.sheetnames:
        wb.remove(wb[name])
    return wb.create_sheet(name)

def GenerateTestCase(INPUT_XLSX: Path, OUTPUT_CAPL: Path):

    if not os.path.exists(INPUT_XLSX):
        raise FileNotFoundError(INPUT_XLSX)

    wb = load_workbook(INPUT_XLSX)
    ext = wb["ExtractedTable"]

    pre_ws = wb["Precondtions"] if "Precondtions" in wb.sheetnames else wb["Preconditions"]
    pre = read_preconditions(pre_ws)

    sessions = detect_sessions(ext)

    ws = recreate_sheet(wb, "Diag TestCase")

    headers = [
        "S.No.","Test ID No","Test Name","Test Description",
        "Test Environment","Traceability","Test Mode",
        "Test Step","Expected Result","Actual Result","Test Execution status"
    ]
    ws.append(headers)

    tc_no = 1

    for r in range(2, ext.max_row + 1):
        service = safe(ext.cell(r, 1).value)
        req = safe(ext.cell(r, 2).value)
        resp = safe(ext.cell(r, 3).value)

        if not service or not req:
            continue

        for sess_name, sess_col in sessions:
            allowed = "no" not in safe(ext.cell(r, sess_col).value).lower()

            steps = []
            exp = []

            # Step 1: Init
            steps.append(pre["init_step"])
            exp.append(pre["init_exp"])

            # Step 2: Default Session
            def_req, def_resp = find_session_req_resp(ext, sessions[0][0])
            steps.append(f"Request Service Default Session {def_req}")
            exp.append(f"Verify positive response {def_resp}")

            # Step 3: Target session (if not Default)
            if sess_name != sessions[0][0]:
                sreq, sresp = find_session_req_resp(ext, sess_name)
                steps.append(f"Request Service {sess_name} {sreq}")
                exp.append(f"Verify positive response {sresp}")

            # Step 4: Service
            steps.append(f"Request service {req}")
            if allowed:
                exp.append(f"Verify Positive response as {resp}")
            else:
                exp.append(f"Verify Negative response (NRC). ECU remains in {sess_name}")

            # Step 5: Cleanup
            steps.append(pre["cleanup_step"])
            exp.append(pre["cleanup_exp"])

            start_row = ws.max_row + 1
            for i in range(len(steps)):
                if i == 0:
                    ws.append([
                        tc_no,
                        f"Test_D_{tc_no:02d}",
                        f"Service {service} {req} with {sess_name}",
                        f"{'Verify positive' if allowed else 'Verify negative'} response for {service} in {sess_name}",
                        pre["env"], pre["trace"], pre["mode"],
                        steps[i], exp[i], "", ""
                    ])
                else:
                    ws.append(["","","","","","","",steps[i],exp[i],"",""])

            end_row = ws.max_row

            for c in list(range(1,8)) + [10,11]:
                ws.merge_cells(start_row=start_row, start_column=c, end_row=end_row, end_column=c)
                ws.cell(start_row, c).alignment = CENTER_ALIGN

            for rr in range(start_row, end_row + 1):
                ws.cell(rr, 8).alignment = LEFT_WRAP
                ws.cell(rr, 9).alignment = LEFT_WRAP

            tc_no += 1

    for r in range(1, ws.max_row + 1):
        for c in range(1, 8):
            ws.cell(r, c).alignment = CENTER_ALIGN

    for c in range(1, 12):
        ws.column_dimensions[get_column_letter(c)].width = 24

    wb.save(OUTPUT_XLSX)
    print("Diag TestCase generation completed successfully.")

def main():

    global INPUT_XLSX, OUTPUT_XLSX
    argv = sys.argv
    if len(argv) != 2:
        print("Usage: python excel_to_capl_backend.py <input_xlsx> <output_capl>")
        sys.exit(1)
    INPUT_XLSX = Path(argv[1])
    OUTPUT_XLSX = INPUT_XLSX
    try:
        GenerateTestCase(INPUT_XLSX, OUTPUT_XLSX)
    except Exception as exc:
        print(f"ERROR: Exception during generation: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
