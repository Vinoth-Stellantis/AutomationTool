import re
import sys
from pathlib import Path
from openpyxl import load_workbook

# ---------------- helpers ----------------
def safe(v):
    return "" if v is None else str(v).strip()


def sanitize(s):
    s = re.sub(r'[^0-9A-Za-z]+', '_', str(s))
    s = re.sub(r'_+', '_', s).strip('_')
    return s if s else "item"


def parse_bytes(s):
    out = []
    for t in re.split(r'[\s,;:-]+', safe(s)):
        if re.fullmatch(r'[0-9A-Fa-f]{2}', t):
            out.append(int(t, 16))
    return out


# ---------------- Excel Session Detection ----------------
def detect_sessions(ws):
    sessions = []
    col = 4  # Column D
    while True:
        name = safe(ws.cell(1, col).value)
        if not name:
            break
        sessions.append((name, col))
        col += 1
    return sessions


def find_session_req(ws, session_name):
    for r in range(2, ws.max_row + 1):
        if safe(ws.cell(r, 1).value) == session_name:
            return safe(ws.cell(r, 2).value)
    return ""

def generateCAPLforDID(INPUT_XLSX: Path, OUTPUT_CAPL: Path):
    # ---------------- main ----------------
    wb = load_workbook(INPUT_XLSX)
    ext = wb["ExtractedTable"]

    sessions = detect_sessions(ext)
    default_session = sessions[0][0]

    capl_vars = []
    actual_funcs = []
    testcase_funcs = []
    main_calls = []

    tc_no = 1

    for r in range(2, ext.max_row + 1):
        service = safe(ext.cell(r, 1).value)
        req_str = safe(ext.cell(r, 2).value)
        resp_str = safe(ext.cell(r, 3).value)
        #print(service)
        if not service or not req_str:
            continue

        for sess_name, sess_col in sessions:
            allowed = "no" not in safe(ext.cell(r, sess_col).value).lower()

            base = sanitize(req_str)
            
            first_byte = req_str.split()[0]
            #print(first_byte)
            #if(first_byte == "10"):
                #print("10 is correct")

            serviceProcessed = re.sub(r'[^A-Za-z]', '_', service) 
            targetServiceProcessed = re.sub(r'[^A-Za-z]', '_', sess_name)

            actual_fn = f"Actual_TestCase_{tc_no}"
            testcase_fn = f"Testcase_{tc_no}_{serviceProcessed}_with_active_{targetServiceProcessed}"
            #print(sess_name)
            main_calls.append(testcase_fn)

            # request bytes
            req_bytes = parse_bytes(req_str)
            req_var = f"req_{base}_{tc_no}"
            capl_vars.append(
                f"  byte {req_var}[{len(req_bytes)}] = "
                f"{{{', '.join(f'0x{b:02X}' for b in req_bytes)}}};\n"
            )

            # session requests (dynamic)
            def_req = parse_bytes(find_session_req(ext, default_session))
            tgt_req = parse_bytes(find_session_req(ext, sess_name))
            #print(sess_name)
            capl_vars.append(
                f"  byte session_{tc_no}_def[{len(def_req)}] = "
                f"{{{', '.join(f'0x{b:02X}' for b in def_req)}}};\n"
            )

            if sess_name != default_session:
                capl_vars.append(
                    f"  byte session_{tc_no}_tgt[{len(tgt_req)}] = "
                    f"{{{', '.join(f'0x{b:02X}' for b in tgt_req)}}};\n"
                )

            # -------- ACTUAL FUNCTION --------
            L = []
            L.append(f"void {actual_fn}()")
            L.append("{")
        # L.append(f"  diagRequest {DIAG_PATTERN} reqSess;")   #object moved to Variables
        # L.append("")
            L.append(f"  SetLoggingFile();")
            L.append(f"  startLogging();")
            L.append("")
        
            # Step 1: Default Session
            L.append(
                f'  testStep("Step 1","Switch to {default_session} - send {find_session_req(ext, default_session)}");'
            )
            L.append(f"  diagResize(reqSess,{len(def_req)});")
            L.append(f"  diagSetPrimitiveData(reqSess,session_{tc_no}_def,{len(def_req)});")
            L.append("  diagSendRequest(reqSess);")
            L.append(f"  testWaitForDiagRequestSent(reqSess,TimeoutRequest);")
            L.append("  testReportWriteDiagObject(reqSess);")
            L.append("")

            # Step 1.1: Default Session Response
            L.append(
                f'  testStep("Step 1.1","Waiting for response");'
            )
            L.append(f"  switch(TestWaitForDiagResponse(reqSess,TimeoutResponse))")
            L.append("  {")
            L.append("    case 0: TestStepFail(\"Result\",\"No answer from ECU!\"); break;")
            L.append("    case 1:")
            L.append("      TestReportWriteDiagResponse(reqSess);")

            if allowed:
                if(first_byte == "10"):
                    L.append("      if(diagGetLastResponseCode(reqSess)==-1){")
                    L.append("      temp = checkP2andP2StarTiming();")
                    L.append("        if(temp == 3)")
                    L.append("          TestStepFail(\"Result\",\"P2 and P2* Timings are Incorrect\");")
                    L.append("        else if(temp == 2)")
                    L.append("          TestStepFail(\"Result\",\"Incorrect P2 Timing \");")
                    L.append("        else if(temp == 1)")
                    L.append("          TestStepFail(\"Result\",\"Incorrect P2* Timing \");")
                    L.append("        else")
                    L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                    L.append("      }")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Negative response received\");")

                else:
                    L.append("      if(diagGetLastResponseCode(reqSess)==-1)")
                    L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Negative response received\");")

            else:
                L.append("      if(diagGetLastResponseCode(reqSess)==-1)")
                L.append("          TestStepPass(\"Result\",\"Postive response received\");")
                L.append("      else")
                L.append("        TestStepFail(\"Result\",\"Unexpected Negative response\");")

            L.append("      break;")
            L.append("    default: TestStepFail(\"Result\",\"Internal error\");")
            L.append("  }")
            L.append("")
            L.append(f"  testWaitForTimeout(200);")
            L.append("")


            # Step 2: Target Session
            if sess_name != default_session:
                L.append(
                    f'  testStep("Step 2","Switch to {sess_name} - send {find_session_req(ext, sess_name)}");'
                )
                L.append(f"  diagResize(reqSess,{len(tgt_req)});")
                L.append(f"  diagSetPrimitiveData(reqSess,session_{tc_no}_tgt,{len(tgt_req)});")
                L.append("  diagSendRequest(reqSess);")
                L.append(f"  testWaitForDiagRequestSent(reqSess,TimeoutRequest);")
                L.append("  testReportWriteDiagObject(reqSess);")
                L.append("")

                # Step 2: Target Session Response
                L.append(
                    f'  testStep("Step 2.1","Waiting for response");'
                )
                L.append(f"  switch(TestWaitForDiagResponse(reqSess,TimeoutResponse))")
                L.append("  {")
                L.append("    case 0: TestStepFail(\"Result\",\"No answer from ECU!\"); break;")
                L.append("    case 1:")
                L.append("      TestReportWriteDiagResponse(reqSess);")

                if allowed:
                    if(first_byte == "10"):
                        L.append("      if(diagGetLastResponseCode(reqSess)==-1){")
                        L.append("      temp = checkP2andP2StarTiming();")
                        L.append("        if(temp == 3)")
                        L.append("          TestStepFail(\"Result\",\"P2 and P2* Timings are Incorrect\");")
                        L.append("        else if(temp == 2)")
                        L.append("          TestStepFail(\"Result\",\"Incorrect P2 Timing \");")
                        L.append("        else if(temp == 1)")
                        L.append("          TestStepFail(\"Result\",\"Incorrect P2* Timing \");")
                        L.append("        else")
                        L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                        L.append("      }")

                    else:
                        L.append("      if(diagGetLastResponseCode(reqSess)==-1)")
                        L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                        L.append("      else")
                        L.append("        TestStepFail(\"Result\",\"Negative response received\");")

                else:
                    L.append("      if(diagGetLastResponseCode(reqSess)==-1)")
                    L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Unexpected Negative response\");")

                L.append("      break;")
                L.append("    default: TestStepFail(\"Result\",\"Internal error\");")
                L.append("  }")
                L.append("")
                L.append(f"  testWaitForTimeout(200);")
                L.append("")

            # Step 3: Service
            if sess_name != default_session:
                L.append(f'  testStep("Step 3","Send request {req_str}");')
            else:
                L.append(f'  testStep("Step 2","Send request {req_str}");')
            L.append(f"  diagResize(reqSess,{len(req_bytes)});")
            L.append(f"  diagSetPrimitiveData(reqSess,{req_var},{len(req_bytes)});")
            L.append("  diagSendRequest(reqSess);")
            L.append(f"  testWaitForDiagRequestSent(reqSess,TimeoutRequest);")
            L.append("  testReportWriteDiagObject(reqSess);")
            L.append("")

            # Step 4: Response
            if sess_name != default_session:
                L.append('  testStep("Step 3.1","Waiting for response");')
            else:
                L.append(f'  testStep("Step 2.1","Waiting for response");')
            L.append(f"  switch(TestWaitForDiagResponse(reqSess,TimeoutResponse))")
            L.append("  {")
            L.append("    case 0: TestStepFail(\"Result\",\"No answer from ECU!\"); break;")
            L.append("    case 1:")
            L.append("      TestReportWriteDiagResponse(reqSess);")

            if allowed:
                if(first_byte == "10"):
                    L.append("      if(diagGetLastResponseCode(reqSess)==-1){")
                    L.append("      temp = checkP2andP2StarTiming();")
                    L.append("        if(temp == 3)")
                    L.append("          TestStepFail(\"Result\",\"P2 and P2* Timings are Incorrect\");")
                    L.append("        else if(temp == 2)")
                    L.append("          TestStepFail(\"Result\",\"Incorrect P2 Timing \");")
                    L.append("        else if(temp == 1)")
                    L.append("          TestStepFail(\"Result\",\"Incorrect P2* Timing \");")
                    L.append("        else")
                    L.append("          TestStepPass(\"Result\",\"Positive response received\");")
                    L.append("      }")
                else:
                    L.append("      if(diagGetLastResponseCode(reqSess)==-1)")
                    if "zz" in resp_str.lower():
                        L.append("      TestStepWarning(\"Result\",\"Response contains ZZ bytes\");")
                    else:
                        L.append("        TestStepPass(\"Result\",\"Positive response received\");")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Negative response received\");")

            else:
                if(first_byte == "10"):
                    L.append("      if(diagGetLastResponseCode(reqSess)!=-1)")
                    L.append("          TestStepPass(\"Result\",\"Negative response as expected\");")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Unexpected positive response\");")

                else:
                    L.append("      if(diagGetLastResponseCode(reqSess)!=-1)")
                    L.append("        TestStepPass(\"Result\",\"Negative response as expected\");")
                    L.append("      else")
                    L.append("        TestStepFail(\"Result\",\"Unexpected positive response\");")

            L.append("      break;")
            L.append("    default: TestStepFail(\"Result\",\"Internal error\");")
            L.append("  }")
            L.append("")
            L.append(f"  stopLogging();")
            L.append(f"  testWaitForTimeout(200);")
            L.append("}")
            L.append("")
            

            actual_funcs.append("\n".join(L))

            # -------- TESTCASE WRAPPER --------
            testcase_funcs.append(
                f"testcase {testcase_fn}()\n{{\n  {actual_fn}();\n}}\n"
            )

            tc_no += 1
    
    # ---------------- write CAPL ----------------
    capl = []
    capl.append("variables\n{\n")
    capl.append(f"  diagRequest Dummy-Qualifier.* reqSess; // Tester has to Enter the ECU-Qualifier\n\n")
    capl.append("")
    capl.append('  int TimeoutResponse = 2000;\n')
    capl.append('  int TimeoutRequest = 1000;\n\n')
    capl.append("")
    capl.append('  int temp = 0;\n')
    capl.append('  int P2Time = 50;\n')
    capl.append('  int P2StarTime = 5000;\n')
    capl.append('  char P2Name[30] = "P2_CAN_ECU_max"; // Tester has to confirm the string\n')
    capl.append('  char P2StarName[30] = "P2Star_CAN_ECU_max"; // Tester has to confirm the string\n\n')
    capl.append("")
    capl.append('  char LoggingBlockName[9] = "Logging";\n')
    capl.append('  char LogPath[20] = " "; // Log file storage path; must be configured by the tester before execution\n')
    capl.append('  char LoggingFormat[6] = ".blf";\n\n\n')
    capl.extend(capl_vars)
    capl.append("}\n\n")


    capl.append("int checkP2andP2StarTiming()\n{\n")
    capl.append("  int ans = 0;\n")
    capl.append("  byte P2buffer[2] = {0x00, 0x00};\n")
    capl.append("  byte P2Starbuffer[2] = {0x00, 0x00};\n")
    capl.append("  int P2 = 0;\n")
    capl.append("  int P2Star = 0;\n\n")
    capl.append("  /* Read P2 */\n")
    capl.append("  if (DiagGetRespParameterRaw(reqSess, P2Name, P2buffer, elCount(P2buffer)) == 0)\n")
    capl.append("  {\n")
    capl.append("    P2 = (P2buffer[0] << 8) | P2buffer[1];\n")
    capl.append("  }\n\n")
    capl.append("  /* Read P2* */\n")
    capl.append("  if (DiagGetRespParameterRaw(reqSess, P2StarName, P2Starbuffer, elCount(P2Starbuffer)) == 0)\n")
    capl.append("  {\n")
    capl.append("    P2Star = (P2Starbuffer[0] << 8) | P2Starbuffer[1];\n")
    capl.append("  }\n\n")
    capl.append("  /* Timing checks */\n")
    capl.append("  if ((P2 > P2Time) && (P2Star > P2StarTime))\n")
    capl.append("  {\n")
    capl.append("    ans = 3;   // Both exceeded\n")
    capl.append("  }\n")
    capl.append("  else if (P2 > P2Time)\n")
    capl.append("  {\n")
    capl.append("    ans = 2;   // Only P2* exceeded\n")
    capl.append("  }\n")
    capl.append("  else if (P2Star > P2StarTime)\n")
    capl.append("  {\n")
    capl.append("    ans = 1;   // Only P2 exceeded\n")
    capl.append("  }\n\n")
    capl.append("  return ans;\n")
    capl.append("}\n\n")


    capl.append("void SetLoggingFile()\n{\n")
    capl.append('  char buffer[1000], title[100];\n')
    capl.append('  testGetCurrentTestCaseTitle(title, elcount(title));\n')
    #capl.append(
    #r'  snprintf(buffer,elcount(buffer),"%s\\%s_{LocalTime}.%s",LogPath, title,LoggingFormat);\n'
    #)
    capl.append(r'  snprintf(buffer,elcount(buffer),"%s\\%s_{LocalTime}.%s",LogPath, title,LoggingFormat);// _{LocalTime} is field code.\n')
    capl.append('  setLogFileName(LoggingBlockName, buffer);\n')
    capl.append("}\n\n")

    capl.append("void MainTest()\n{\n")
    capl.append('  TestModuleTitle("UDS Matrix Tests - Dynamic Sessions");\n')
    capl.append('  TestModuleDescription("Generated from Excel - dynamic session columns");\n')
    capl.append('  TestReportAddEngineerInfo("Author","MFPC");\n')
    capl.append('  TestReportAddSetupInfo("Notes","Manual check requried for waring testcases");\n\n')
    capl.append('  TestGroupBegin("AutoGeneratedMatrix","All DID/session tests");\n\n')
    for fn in main_calls:
        capl.append(f"  {fn}();\n")
    capl.append("}\n\n")

    capl.extend(testcase_funcs)
    capl.extend(actual_funcs)
    OUTPUT_CAPL.write_text("".join(capl), encoding="utf-8")


def main():
    global INPUT_XLSX, OUTPUT_CAPL
    argv = sys.argv
    if len(argv) != 3:
        print("Usage: python excel_to_capl_backend.py <input_xlsx> <output_capl>")
        sys.exit(1)
    INPUT_XLSX = Path(argv[1])
    OUTPUT_CAPL = Path(argv[2])
    try:
        generateCAPLforDID(INPUT_XLSX, OUTPUT_CAPL)
    except Exception as exc:
        print(f"ERROR: Exception during generation: {exc}")
        sys.exit(1)

# ---------------- RUN ----------------
if __name__ == "__main__":
    main()
