#!/usr/bin/env python3
"""
excel_to_capl_backend.py

Backend wrapper around the original generator:
 - Accepts two CLI positional args: <input_xlsx> <output_capl>
 - Keeps RX_MESSAGE_NAME, DIAG_REQUEST_PATTERN, TIMEOUT_MS hardcoded as requested.
 - Does NOT change the generation logic.
 - Prints "OK: <path>" on success.

Usage:
    python excel_to_capl_backend.py <input_xlsx> <output_capl>
"""
import re
import sys
import pandas as pd
from pathlib import Path

# ---------------- HARDCODED (do not change) ----------------
RX_MESSAGE_NAME = "61"
DIAG_REQUEST_PATTERN = "ASU_ASU_00D0_00000000_001.*"
TIMEOUT_MS = 2500
# ---------------------------------------------------------

# ---- Default (will be overridden by CLI args) ----
INPUT_XLSX = None
OUTPUT_CAPL = None
# --------------------------------------------------

# ---- helpers (unchanged logic) ----
def to_tokens(raw):
    if pd.isna(raw):
        return []
    parts = re.split(r'[\s,;:-]+', str(raw).strip())
    return [p for p in parts if p != ""]


def fixed_hex_bytes_from_response(resp_str):
    tokens = to_tokens(resp_str)
    out = []
    for t in tokens:
        t2 = t.strip("()")
        if re.fullmatch(r'[0-9A-Fa-f]{1,2}', t2):
            out.append(int(t2, 16))
        else:
            break
    return out


def has_zz_token(resp_str):
    tokens = to_tokens(resp_str)
    return any(t.strip().lower() == 'zz' for t in tokens)


def to_byte_list_from_request(req_str):
    tokens = to_tokens(req_str)
    out = []
    for t in tokens:
        t2 = t.strip("()")
        if re.fullmatch(r'[0-9A-Fa-f]{1,2}', t2):
            out.append(int(t2, 16))
    return out


def sanitize_name(s):
    s = str(s)
    s = re.sub(r'[^0-9A-Za-z]+', '_', s)
    s = re.sub(r'_+', '_', s).strip('_')
    if s == '':
        s = 'item'
    if re.match(r'^\d', s):
        s = "_" + s
    return s


def cell_yes(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return False
    s = str(val).strip().lower()
    if s in ["yes", "(yes)", "y"]:
        return True
    return "yes" in s


def capl_array_decl(var_name, byte_list):
    arr_len = len(byte_list)
    elems = ", ".join(f"0x{b:02X}" for b in byte_list) if arr_len > 0 else ""
    return f"  byte {var_name}[{arr_len}] = {{{elems}}};\n", arr_len


def make_header_compare_code(resp_var_name, resp_len, mismatch_idx_var="mismatch_idx", expected_var="expected_byte", actual_var="actual_byte", hdr_offset=1):
    lines = []
    lines.append("    header_ok = 1;")
    lines.append(f"    {mismatch_idx_var} = -1;")
    lines.append(f"    {expected_var} = 0;")
    lines.append(f"    {actual_var} = 0;")

    if resp_len == 3:
        lines.append("    // Special-case: 3-byte header — choose indices based on DLC")
        lines.append("    if (Msg_rx.dlc < 10)")
        lines.append("    {")
        for i, msg_idx in enumerate([1, 2, 3]):
            lines.append(f"      if (Msg_rx.byte({msg_idx}) != {resp_var_name}[{i}])")
            lines.append("      {")
            lines.append(f"        {mismatch_idx_var} = {i};")
            lines.append(f"        {expected_var} = {resp_var_name}[{i}];")
            lines.append(f"        {actual_var} = Msg_rx.byte({msg_idx});")
            lines.append("        header_ok = 0;")
            lines.append("      }")
        lines.append("    }")
        lines.append("    else")
        lines.append("    {")
        for i, msg_idx in enumerate([2, 3, 4]):
            lines.append(f"      if (Msg_rx.byte({msg_idx}) != {resp_var_name}[{i}])")
            lines.append("      {")
            lines.append(f"        {mismatch_idx_var} = {i};")
            lines.append(f"        {expected_var} = {resp_var_name}[{i}];")
            lines.append(f"        {actual_var} = Msg_rx.byte({msg_idx});")
            lines.append("        header_ok = 0;")
            lines.append("      }")
        lines.append("    }")
    else:
        for i in range(resp_len):
            msg_idx = hdr_offset + i
            lines.append(f"    if (Msg_rx.byte({msg_idx}) != {resp_var_name}[{i}])")
            lines.append("    {")
            lines.append(f"      {mismatch_idx_var} = {i};")
            lines.append(f"      {expected_var} = {resp_var_name}[{i}];")
            lines.append(f"      {actual_var} = Msg_rx.byte({msg_idx});")
            lines.append("      header_ok = 0;")
            lines.append("    }")

    return "\n".join(lines)


def session_subfunc_from_name(header_name):
    if header_name is None:
        return 0x04
    hn = header_name.lower()
    m = re.search(r'0x([0-9a-f]{1,2})', hn)
    if m:
        return int(m.group(1), 16)
    m2 = re.search(r'\(([0-9]{1,3})\)', hn)
    if m2:
        try:
            val = int(m2.group(1), 10)
            if 0 <= val <= 0xFF:
                return val
        except:
            pass
    if 'default' in hn:
        return 0x01
    if 'program' in hn:
        return 0x02
    if 'extended' in hn:
        return 0x03
    return 0x04

# ---- main generation logic (kept intact) ----
def generate_capl(input_xlsx: Path, output_capl: Path):
    if not input_xlsx.exists():
        print(f"ERROR: Excel file not found: {input_xlsx}")
        sys.exit(1)

    df = pd.read_excel(input_xlsx, sheet_name=0, dtype=str)
    df.columns = [c.strip() for c in df.columns]

    base_required = ["Service/Job", "Request", "Response"]
    for col in base_required:
        if col not in df.columns:
            print(f"ERROR: Missing required column '{col}' in Excel.")
            sys.exit(1)

    if len(df.columns) <= 3:
        print("ERROR: No session columns found. Add at least one session column after 'Response'.")
        sys.exit(1)

    session_columns = list(df.columns[3:])
    session_arrays = {}
    for hdr in session_columns:
        subfunc = session_subfunc_from_name(hdr)
        varname = f"session_{sanitize_name(hdr)}Req"
        session_arrays[hdr] = ([0x10, subfunc], varname)

    global_array_decls = []
    test_functions_code = []
    wrapper_functions_code = []
    wrapper_names = []
    wrapper_to_called_fns = {}

    for idx, row in df.iterrows():
        service_name = row["Service/Job"] if not pd.isna(row["Service/Job"]) else f"Row{idx}"
        req_str = row["Request"] if not pd.isna(row["Request"]) else ""
        resp_str = row["Response"] if not pd.isna(row["Response"]) else ""

        row_supported_sessions = []
        for hdr in session_columns:
            if hdr in row and cell_yes(row[hdr]):
                row_supported_sessions.append(hdr)

        req_bytes = to_byte_list_from_request(req_str)
        resp_hdr_bytes = fixed_hex_bytes_from_response(resp_str)
        resp_has_zz = has_zz_token(resp_str)

        base_name = sanitize_name(service_name)
        req_var_name = f"req_{base_name}_{idx}"
        resp_var_name = f"exp_{base_name}_{idx}"

        req_decl, req_len = capl_array_decl(req_var_name, req_bytes)
        resp_decl, resp_len = capl_array_decl(resp_var_name, resp_hdr_bytes)

        global_array_decls.append(req_decl)
        global_array_decls.append(resp_decl)

        info = {
            "service_name": service_name.replace('"', '\\"'),
            "req_str": req_str.replace('"', '\\"'),
            "resp_str": resp_str.replace('"', '\\"'),
            "req_var": req_var_name,
            "req_len": req_len,
            "resp_var": resp_var_name,
            "resp_len": resp_len,
            "has_zz": resp_has_zz,
        }

        if not row_supported_sessions:
            wrapper_name = f"{base_name}_{idx}"
            wrapper_names.append(wrapper_name)
            wrapper_to_called_fns[wrapper_name] = []
            continue

        fns_for_row = []
        for hdr in row_supported_sessions:
            session_label = hdr
            sess_bytes, sess_arr_name = session_arrays[hdr]
            sess_arr_len = len(sess_bytes)
            session_kind_name = sanitize_name(hdr)
            fn_name = f"Test_{base_name}_{session_kind_name}_{idx}"
            fns_for_row.append(fn_name)

            lines = []
            lines.append(f"void {fn_name}()")
            lines.append("{")
            lines.append("  // Local variables")
            lines.append(f"  diagRequest {DIAG_REQUEST_PATTERN} reqSess;")
            lines.append(f"  diagRequest {DIAG_REQUEST_PATTERN} req;")
            lines.append("  int responseReceived_local = 0;")
            lines.append("  int header_ok = 1;")
            lines.append("  int mismatch_idx = -1;")
            lines.append("  int expected_byte = 0;")
            lines.append("  int actual_byte = 0;")
            lines.append("  byte sid = 0x00;")
            lines.append("  byte msg_byte3 = 0x00;")
            lines.append("  char test_msg[200];")
            lines.append("")
            lines.append(f'  testCaseTitle("{service_name}", "With {session_label}");')
            lines.append(f'  testStep("Step 1","Request {session_label} - Send 0x10 {sess_bytes[1]:02X}");')
            lines.append("  // Prepare and send session switch request")
            lines.append(f"  diagResize(reqSess, {sess_arr_len});")
            lines.append(f"  diagSetPrimitiveData(reqSess, {sess_arr_name}, {sess_arr_len});")
            lines.append("  diagSendRequest(reqSess);")
            lines.append(f"  responseReceived_local = TestWaitForMessage(Msg_rx.id, {TIMEOUT_MS});")
            lines.append("  if (responseReceived_local == 1)")
            lines.append("  {")
            lines.append("    TestGetWaitEventMsgData(Msg_rx);")
            lines.append(f'   snprintf(test_msg, elCount(test_msg), "0x%X,0x%X,0x%X,0x%X,0x%X ",Msg_rx.byte(1),Msg_rx.byte(2),Msg_rx.byte(3),Msg_rx.byte(4),Msg_rx.byte(5));')
            lines.append(f'    testStep("Response",test_msg);')
            lines.append("  }")
            lines.append("  else")
            lines.append("  {")
            lines.append(f'    snprintf(test_msg, elCount(test_msg), "Session switch: No response within timeout ({TIMEOUT_MS} ms)." );')
            lines.append("    TestStepFail(test_msg);")
            lines.append("  }")
            lines.append("")
            lines.append("  testWaitForTimeout(200);")
            lines.append(f'  testStep("Step 2","Request {info["req_str"]} and wait for response");')
            lines.append("  // Prepare and send the target request")
            lines.append(f"  diagResize(req, {info['req_len']});")
            lines.append(f"  diagSetPrimitiveData(req, {info['req_var']}, {info['req_len']});")
            lines.append("  diagSendRequest(req);")
            lines.append(f"  responseReceived_local = TestWaitForMessage(Msg_rx.id, {TIMEOUT_MS});")
            lines.append("  if (responseReceived_local == 1)")
            lines.append("  {")
            lines.append("    TestGetWaitEventMsgData(Msg_rx);")
            lines.append(f'   snprintf(test_msg, elCount(test_msg), " 0x%X,0x%X,0x%X,0x%X,0x%X ",Msg_rx.byte(1),Msg_rx.byte(2),Msg_rx.byte(3),Msg_rx.byte(4),Msg_rx.byte(5));')
            lines.append(f'    testStep("Response",test_msg);')
            lines.append("    sid = Msg_rx.byte(1);")
            lines.append("    msg_byte3 = Msg_rx.byte(3);")

            if info["resp_len"] > 0:
                lines.append("    // compare expected response header bytes")
                header_compare_block = make_header_compare_code(info["resp_var"], info["resp_len"],
                                                               mismatch_idx_var="mismatch_idx",
                                                               expected_var="expected_byte",
                                                               actual_var="actual_byte",
                                                               hdr_offset=1)
                lines.append(header_compare_block)
                lines.append("    if (header_ok == 1)")
                lines.append("    {")
                lines.append(f'      snprintf(test_msg, elCount(test_msg), "{info["service_name"]} ({info["req_str"]}): Positive response header OK in {session_label}.");')
                lines.append("      TestStepPass(test_msg);")
                if info["has_zz"]:
                    lines.append(f'      snprintf(test_msg, elCount(test_msg), "{info["service_name"]} ({info["resp_str"]}): NOTE: Excel Response contains ZZ (variable payload)");')
                    lines.append("      TestStepWarning(test_msg);")
                lines.append("    }")
                lines.append("    else")
                lines.append("    {")
                lines.append('      snprintf(test_msg, elCount(test_msg), "%s (%s): Response header mismatch in ' + session_label + '. Mismatch at byte %d: expected 0x%02X got 0x%02X", "' + info["service_name"] + '", "' + info["req_str"] + '", mismatch_idx+1, expected_byte, actual_byte);')
                lines.append("      TestStepFail(test_msg);")
                lines.append("    }")
            else:
                lines.append('    // No explicit response header; consider any non-0x7F as positive')
                lines.append("    if (sid != 0x7F)")
                lines.append(f'    {{ snprintf(test_msg, elCount(test_msg), "{info["service_name"]} ({info["req_str"]}): Non-negative response (assumed positive) in {session_label}. SID=0x%02X B3=0x%02X", sid, msg_byte3); TestStepPass(test_msg); }}')
                lines.append("    else")
                lines.append(f'    {{ snprintf(test_msg, elCount(test_msg), "{info["service_name"]} ({info["req_str"]}): Negative response received but positive expected. NRC=0x%02X", msg_byte3); TestStepFail(test_msg); }}')

            lines.append("  }")
            lines.append("  else")
            lines.append("  {")
            lines.append(f'    snprintf(test_msg, elCount(test_msg), "{info["service_name"]} ({info["req_str"]}): No response within timeout ({TIMEOUT_MS} ms).");')
            lines.append("    TestStepFail(test_msg);")
            lines.append("  }")
            lines.append("  testWaitForTimeout(200);")
            lines.append("}")
            lines.append("")

            test_functions_code.append("\n".join(lines))

            wrapper_name = f"{base_name}_{session_kind_name}_{idx}"
            wrapper_names.append(wrapper_name)
            wrapper_to_called_fns[wrapper_name] = [fn_name]

    for wrapper, called_fns in wrapper_to_called_fns.items():
        wlines = []
        wlines.append(f"testcase  {wrapper}()")
        wlines.append("{")
        if called_fns:
            called = called_fns[0]
            wlines.append(f'  // Wrapper calling the test function for {called}')
            for fn in called_fns:
                wlines.append(f"  {fn}();")
        else:
            wlines.append('  // No supported sessions for this row — no test functions generated.')
        wlines.append("}")
        wlines.append("")
        wrapper_functions_code.append("\n".join(wlines))

    capl_lines = []
    capl_lines.append("/*@!Encoding:65001*/\n")
    capl_lines.append("// Auto-generated CAPL test module (dynamic sessions)\n\n")

    capl_lines.append("variables\n{\n")
    capl_lines.append(f"  linFrame {RX_MESSAGE_NAME} Msg_rx;\n")
    capl_lines.append("  byte nrc = 0x00;\n")
    capl_lines.append("  int responseReceived = 0;\n")
    for hdr, (sess_bytes, sess_arr_name) in session_arrays.items():
        arr_decl, _ = capl_array_decl(sess_arr_name, sess_bytes)
        capl_lines.append(arr_decl)
    for decl in global_array_decls:
        capl_lines.append(decl)
    capl_lines.append("}\n\n")

    capl_lines.append("void MainTest()\n{\n")
    capl_lines.append('  TestModuleTitle("Auto-generated UDS Matrix Tests - Dynamic Sessions");\n')
    capl_lines.append('  TestModuleDescription("Generated from Excel - dynamic session columns");\n')
    capl_lines.append('  TestReportAddEngineerInfo("Author","Python Generator");\n')
    capl_lines.append('  TestReportAddSetupInfo("Notes","Auto-generated tests - check warnings (ZZ) manually");\n\n')
    capl_lines.append('  TestGroupBegin("AutoGeneratedMatrix","All DID/session tests");\n\n')

    for w in wrapper_names:
        capl_lines.append(f"  {w}();\n")

    capl_lines.append("\n  TestGroupEnd();\n")
    capl_lines.append("}\n\n")

    capl_lines.append("// Generated individual test functions\n")
    capl_lines.append("\n".join(test_functions_code))

    capl_lines.append("\n// Generated wrapper functions (one per "
                     "session/yes cell, declared as 'testcase')\n")
    capl_lines.append("\n".join(wrapper_functions_code))

    try:
        with open(output_capl, "w", encoding="utf-8") as f:
            f.write("".join(capl_lines))
    except Exception as e:
        print(f"Failed to write CAPL file: {e}")
        sys.exit(1)

    print(f"OK: Generated CAPL: {output_capl}")


# ---- CLI entrypoint ----
def main():
    global INPUT_XLSX, OUTPUT_CAPL
    argv = sys.argv
    if len(argv) != 3:
        print("Usage: python excel_to_capl_backend.py <input_xlsx> <output_capl>")
        sys.exit(1)
    INPUT_XLSX = Path(argv[1])
    OUTPUT_CAPL = Path(argv[2])
    try:
        generate_capl(INPUT_XLSX, OUTPUT_CAPL)
    except Exception as exc:
        print(f"ERROR: Exception during generation: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
