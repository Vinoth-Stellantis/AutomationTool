from bs4 import BeautifulSoup
from pathlib import Path
from datetime import datetime
import sys

#INPUT_HTML = Path("canoe_report.html")
#OUTPUT_HTML = Path("canoe_report_editable.html")
def ConvertReport(INPUT_HTML: Path, OUTPUT_HTML: Path):

    html = INPUT_HTML.read_text(encoding="utf-8", errors="ignore")
    soup = BeautifulSoup(html, "html.parser")

    # =====================================================
    # 1. REMOVE "TEST FAILED" BANNER
    # =====================================================
    for td in soup.find_all("td", class_="NegativeResult"):
        if "test failed" in td.get_text(strip=True).lower():
            td.parent.parent.decompose()

    for td in soup.find_all("td", class_="CellNoColor"):
        if "logging timestamp" in td.get_text(strip=True).lower():
            td.decompose()

    # -----------------------------------------------------
    # REMOVE: <div class="Indentation">Warnings occured during test execution.</div>
    # -----------------------------------------------------
    for div in soup.find_all("div", class_="Indentation"):
        if div.get_text(strip=True).lower() == "warnings occured during test execution.":
            div.decompose()
            break  # remove only first match

    # =====================================================
    # ADD TOTAL EXECUTION TIME (AFTER TEST END ROW)
    # =====================================================

    start_time = None
    end_time = None
    end_row = None

    for row in soup.find_all("tr"):
        cells = row.find_all("td", class_="CellNoColor")
        if len(cells) < 2:
            continue

        label = cells[0].get_text(strip=True).lower()

        if "test begin" in label:
            start_time = cells[1].get_text(strip=True)

        elif "test end" in label:
            end_time = cells[1].get_text(strip=True)
            end_row = row   # store Test end row

    # If both found → calculate and insert
    if start_time and end_time and end_row:

        fmt = "%Y-%m-%d %H:%M:%S"
        start_dt = datetime.strptime(start_time, fmt)
        end_dt = datetime.strptime(end_time, fmt)

        duration = end_dt - start_dt

        total_seconds = int(duration.total_seconds())
        hours = total_seconds // 3600
        minutes = (total_seconds % 3600) // 60
        seconds = total_seconds % 60

        formatted_duration = f"{hours:02}:{minutes:02}:{seconds:02}"

        # ---- Create new row
        new_row = soup.new_tag("tr")

        label_td = soup.new_tag("td", **{
            "class": "CellNoColor",
            "style": "padding-right: 0.5em;"
        })
        label_td.string = "Total execution time: "

        value_td = soup.new_tag("td", **{
            "class": "CellNoColor",
            "style": "padding-right: 0.5em;"
        })
        value_td.string = formatted_duration

        empty_td = soup.new_tag("td", **{"class": "CellNoColor"})
        empty_td.string = ""

        new_row.extend([label_td, value_td, empty_td])

        # ✅ Insert AFTER Test end row
        end_row.insert_after(new_row)

    # -----------------------------------------------------
    # FIND "Test Case Results" HEADING
    # -----------------------------------------------------
    heading = soup.find(
        "div",
        class_="Heading4",
        string=lambda text: text and "Test Case Results" in text
    )

    if heading:

  
        # 1️⃣ Add Chart.js script (only if not already present)
        if not soup.find("script", src="https://cdn.jsdelivr.net/npm/chart.js"):
            chart_script = soup.new_tag(
                "script",
                src="https://cdn.jsdelivr.net/npm/chart.js"
            )
            heading.insert_before(chart_script)

        # 2️⃣ Create Chart Container
        chart_div = soup.new_tag("div", id="chartContainer")
        chart_div["style"] = """
            position: absolute;
            right: 200px;
            margin-top: -220px;
            width: 240px;
            height: 240px;
        """

        canvas = soup.new_tag("canvas", id="passFailChart")
        chart_div.append(canvas)

        # 3️⃣ Insert BEFORE the heading
        heading.insert_before(chart_div)


    # =====================================================
    # FIX STATISTICS ORDER + ADD NOT EXECUTED (ONLY ONCE)
    # =====================================================

    overview_table = soup.find("table", class_="OverviewTable")

    if overview_table:

        rows = overview_table.find_all("tr")

        overall = 0
        executed = 0
        failed_row = None

        # Remove any existing "Not executed" rows (to avoid duplicates)
        for row in rows:
            cells = row.find_all("td")
            if not cells:
                continue

            label = cells[0].get_text(strip=True).lower()

            if "not executed test cases" in label:
                row.decompose()

        # Re-fetch rows after removal
        rows = overview_table.find_all("tr")

        for row in rows:
            cells = row.find_all("td")
            if not cells:
                continue

            label = cells[0].get_text(strip=True).lower()

            if "overall number of test cases" in label:
                overall = int(cells[1].get_text(strip=True))

            elif "executed test cases" in label:
                executed = int(cells[1].get_text(strip=True))

            elif "test cases failed" in label:
                failed_row = row

        # ---- Calculate Not Executed
        not_executed = overall - executed
        percent = round((not_executed / overall) * 100) if overall else 0

        # ---- Create Not Executed Row
        new_row = soup.new_tag("tr")

        label_td = soup.new_tag("td", **{"class": "DefineCell"})
        label_td.string = "Not executed test cases "

        value_td = soup.new_tag("td", **{"class": "NumberCell"})
        value_td.string = str(not_executed)

        percent_td = soup.new_tag("td", **{"class": "DefaultCell"})
        percent_td.string = f"{percent}% of all test cases"

        new_row.extend([label_td, value_td, percent_td])

        # Insert AFTER failed row (bottom position)
        if failed_row:
            failed_row.insert_after(new_row)


    # =====================================================
    # 2. ADD SAVE + LOCK BUTTONS
    # =====================================================
    btn_container = soup.new_tag("div")
    btn_container["style"] = "position:fixed;top:10px;right:20px;z-index:9999;"

    save_btn = soup.new_tag("button")
    save_btn.string = "Save Updates"
    save_btn["onclick"] = "saveEditable()"
    save_btn["style"] = "padding:8px 12px;margin-right:6px;"

    lock_btn = soup.new_tag("button")
    lock_btn.string = "Lock Report"
    lock_btn["onclick"] = "lockAndSave()"
    lock_btn["style"] = "padding:8px 12px;"

    btn_container.extend([save_btn, lock_btn])
    soup.body.insert(0, btn_container)

    # =====================================================
    # 3. ADD DROPDOWN FOR WARNING ROWS
    # =====================================================
    for cell in soup.find_all("td", class_="WarningCell"):
        if cell.get_text(strip=True).lower() != "warning":
            continue

        row = cell.find_parent("tr")
        if not row or not row.get("id"):
            continue

        # ⭐ Initialize state tracking
        row["data-result"] = "pass"

        select = soup.new_tag("select")
        select["onchange"] = f"updateResult('{row['id']}', this.value)"

        opt_pass = soup.new_tag("option", value="pass")
        opt_pass.string = "Pass"
        opt_pass["selected"] = True

        opt_fail = soup.new_tag("option", value="fail")
        opt_fail.string = "Fail"

        select.extend([opt_pass, opt_fail])
        cell.clear()
        cell.append(select)

    # =====================================================
    # 4. FINAL UNIVERSAL JAVASCRIPT
    # =====================================================
    script = soup.new_tag("script")
    script.string = """
    document.addEventListener("DOMContentLoaded", function () {

        let passCount = 0;
        let failCount = 0;

        const rows = document.querySelectorAll(".OverviewTable tr");

        rows.forEach(row => {
            const labelCell = row.querySelector(".DefineCell");
            if (!labelCell) return;

            const label = labelCell.textContent.trim();

            if (label.includes("Test cases passed")) {
                passCount = parseInt(row.querySelector(".NumberCellPositiveResult").textContent.trim());
            }

            if (label.includes("Test cases failed")) {
                failCount = parseInt(row.querySelector(".NumberCellNegativeResult").textContent.trim());
            }
        });

        new Chart(document.getElementById("passFailChart"), {
            type: "pie",
            data: {
                labels: ["Passed", "Failed"],
                datasets: [{
                    data: [passCount, failCount],
                    backgroundColor: ["#28a745", "#dc3545"],
                    borderWidth: 1
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        position: "bottom",
                        labels: { boxWidth: 10 }
                    },
                    title: {
                        display: true,
                        text: "Pass vs Fail"
                    }
                }
            }
        });

    });
    function updateResult(tcRowId, value) {

      const warnRow = document.getElementById(tcRowId);
      if (!warnRow) return;

      const prev = warnRow.dataset.result || "pass";
      if (prev === value) return;

      warnRow.dataset.result = value;

      const resultCell = warnRow.querySelector("td:last-child");
      const tcDiv = warnRow.closest("div[id^='div_']");
      if (!tcDiv) return;

      const tcNumber = tcDiv.id.replace("div_", "");
      const lnk = document.getElementById("lnk_" + tcNumber);
      if (!lnk) return;

      const headingTd = lnk.closest("table").querySelector("td[class^='TestcaseHeading']");
      const headingBig = headingTd.querySelector("big");

      const anchor = headingBig.querySelector("a");
      const anchorName = anchor ? anchor.getAttribute("name") : null;

      let topRow = anchorName
        ? document.querySelector("a[href='#" + anchorName + "']")
        : null;

      topRow = topRow ? topRow.closest("tr") : null;
      if (!topRow) return;

      const topCells = topRow.querySelectorAll("td");

      // ---- Statistics
      const passCell = document.querySelector(".NumberCellPositiveResult");
      const failCell = document.querySelector(".NumberCellNegativeResult");

      let pass = parseInt(passCell.innerText);
      let fail = parseInt(failCell.innerText);

      // ---- Reverse previous state
      if (prev === "pass") pass--;
      if (prev === "fail") fail--;

      // ---- Apply new state
      if (value === "fail") {
        fail++;

        resultCell.style.backgroundColor = "rgb(240,0,0)";
        headingBig.innerHTML = headingBig.innerHTML.replace(/:.*$/, ": Failed");
        headingTd.className = "TestcaseHeadingNegativeResult";

        topCells.forEach(c => {
          if (c.className.includes("Warning")) c.innerHTML = "";
          if (c.className.includes("Positive") || c.className.includes("Warning")) {
            c.className = "NegativeResultCell";
            c.innerText = "fail";
          }
        });

      } else {
        pass++;

        resultCell.style.backgroundColor = "rgb(25,165,88)";
        headingBig.innerHTML = headingBig.innerHTML.replace(/:.*$/, ": Passed");
        headingTd.className = "TestcaseHeadingPositiveResult";

        topCells.forEach(c => {
          if (c.className.includes("Negative")) {
            c.className = "PositiveResultCell";
            c.innerText = "pass";
          }
        });
      }

      // ---- Update counts
      passCell.innerText = pass;
      failCell.innerText = fail;

      // ---- Update percentages
      const rows = document.querySelectorAll(".OverviewTable tr");
      let executed = 0, passPct, failPct;

      rows.forEach(r => {
        if (r.cells[0]?.innerText.includes("Executed"))
          executed = parseInt(r.cells[1].innerText);
        if (r.cells[0]?.innerText.includes("passed"))
          passPct = r.cells[2];
        if (r.cells[0]?.innerText.includes("failed"))
          failPct = r.cells[2];
      });

      if (executed) {
        passPct.innerText = Math.round(pass / executed * 100) + "% of executed test cases";
        failPct.innerText = Math.round(fail / executed * 100) + "% of executed test cases";
      }

      // ---- Force FAIL statistics color
      if (fail > 0) {
        failCell.className = "NumberCellNegativeResult";
        failPct.className = "NumberCellNegativeResult";
      }
    }

    // ---- SAVE / LOCK SUPPORT
    function saveEditable() {

      // Make selected option permanent in HTML
      document.querySelectorAll("select").forEach(sel => {

        const row = sel.closest("tr");
        if (row) row.dataset.result = sel.value;

        // Remove all selected attributes
        sel.querySelectorAll("option").forEach(opt => {
          opt.removeAttribute("selected");
        });

        // Set selected on current value
        const selectedOption = sel.querySelector("option[value='" + sel.value + "']");
        if (selectedOption) {
          selectedOption.setAttribute("selected", "selected");
        }

      });

      download("canoe_report_updated.html");
    }


    function lockAndSave() {
      document.querySelectorAll("select").forEach(sel => {
        sel.parentElement.innerText = sel.value;
      });
      document.querySelectorAll("button").forEach(b => b.remove());
      download("canoe_report_locked.html");
    }

    function download(name) {
      const blob = new Blob(
        [document.documentElement.outerHTML],
        { type: "text/html" }
      );
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = name;
      a.click();
    }
    """
    soup.body.append(script)

    # =====================================================
    # 5. WRITE OUTPUT
    # =====================================================
    OUTPUT_HTML.write_text(str(soup), encoding="utf-8")
    print("Final interactive CANoe report created:", OUTPUT_HTML)


def main():

    global INPUT_HTML, OUTPUT_HTML
    argv = sys.argv
    if len(argv) != 3:
        print("Usage: python excel_to_capl_backend.py <input_xlsx> <output_capl>")
        sys.exit(1)
    INPUT_HTML = Path(argv[1])
    OUTPUT_HTML = Path(argv[2])
    try:
        ConvertReport(INPUT_HTML, OUTPUT_HTML)
    except Exception as exc:
        print(f"ERROR: Exception during generation: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()