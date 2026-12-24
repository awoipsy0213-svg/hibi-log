"""Isolated real-browser regression checks. Never uses production data or credentials."""
import argparse
import io
import json
import os
from pathlib import Path
import threading
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
import zipfile
import xml.etree.ElementTree as ET

from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "test-results" / "responsive"
WIDTHS = (375, 390, 768, 1024, 1440)
HEIGHT = 900

class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)
    def log_message(self, *args):
        pass

def check_width(page, width, screen, checks):
    state = page.evaluate("""() => ({
      width: innerWidth,
      scroll: document.documentElement.scrollWidth,
      nav: document.querySelector('.nav').getBoundingClientRect().toJSON(),
      main: document.querySelector('.wrap').getBoundingClientRect().toJSON(),
      settings: getComputedStyle(document.querySelector('.pc-nav-only')).display,
      pcCell: document.querySelector('.pc-timeline-cell') &&
              getComputedStyle(document.querySelector('.pc-timeline-cell')).display
    })""")
    assert state["width"] == width, (width, state)
    assert state["scroll"] <= width + 1, (screen, width, "page overflow", state["scroll"])
    if width >= 1024:
        assert state["nav"]["x"] == 0 and state["nav"]["height"] >= HEIGHT - 2, state
        assert state["main"]["left"] >= state["nav"]["right"] - 1, state
        assert state["settings"] != "none", state
        if screen == "attendance":
            assert state["pcCell"] != "none", state
    else:
        assert state["nav"]["bottom"] >= HEIGHT - 2 and state["nav"]["height"] < 120, state
        assert state["settings"] == "none", state
        if screen == "attendance":
            assert state["pcCell"] == "none", state
    checks.append(f"{width}px {screen}: layout and viewport")

def tab(page, name):
    page.locator(f'#nav [data-tab="{name}"]').click()

def open_settings(page, width):
    if width >= 1024:
        page.locator("#nav .pc-nav-only").click()
    else:
        page.locator('.top [data-action="settings"]').click()

def save_editor(page):
    page.locator('button[type="submit"][form="editor"]').click()
    expect(page.locator("#dialog")).not_to_be_visible()

def run(browser, base_url):
    checks = []
    errors = []
    context = browser.new_context(
        viewport={"width": 390, "height": HEIGHT},
        timezone_id="Asia/Tokyo",
        accept_downloads=True,
        service_workers="block",
    )
    # The test app is local. No request may reach the production API.
    def handle(route):
        if route.request.url.startswith(base_url + "/") or route.request.url.startswith(("blob:", "data:")):
            route.continue_()
        else:
            route.abort()
    context.route("**/*", handle)
    page = context.new_page()
    page.on("pageerror", lambda error: errors.append(str(error)))
    try:
        page.goto(base_url + "/index.html")
        expect(page.locator(".release-label")).to_have_text("v1.24.0")
        expect(page.locator(".calendar-layout")).to_be_visible()
        date = page.evaluate("today()")
        page.locator('#daypanel [data-action="quick-work"]').click()
        expect(page.locator('#daypanel [data-action="edit"][data-id^="a:"]')).to_be_visible()
        checks.append("mobile quick attendance registration")
        page.locator('#daypanel [data-action="edit"][data-id^="a:"]').click()
        editor = page.locator("#editor")
        editor.locator('[name="start"]').fill("09:00")
        editor.locator('[name="end"]').fill("19:00")
        editor.locator('[name="breakMin"]').fill("60")
        editor.locator('[name="project"]').fill("Responsive test")
        editor.locator('[name="workReason"]').fill("Test")
        editor.locator('[name="note"]').fill("resize draft")
        for width in (1440, 375, 1024, 390):
            page.set_viewport_size({"width": width, "height": HEIGHT})
            expect(editor.locator('[name="end"]')).to_have_value("19:00")
            expect(editor.locator('[name="note"]')).to_have_value("resize draft")
            expect(page.locator("#calculated")).to_have_text("9h")
            box = page.locator("#dialog").bounding_box()
            assert box and box["x"] >= -1 and box["x"] + box["width"] <= width + 1
        checks.append("editor values and calculated hours survive resize")
        save_editor(page)
        page.locator('#daypanel [data-action="add"][data-kind="travel"]').click()
        editor.locator('[name="from"]').fill("Station A")
        editor.locator('[name="to"]').fill("Station B")
        editor.locator('[name="trip"]').select_option("往復")
        editor.locator('[name="unitFare"]').fill("230")
        save_editor(page)
        page.locator('#daypanel [data-action="add"][data-kind="expense"]').click()
        editor.locator('[name="content"]').fill("Test expense")
        editor.locator('[name="amount"]').fill("500")
        save_editor(page)
        checks.append("travel and expense registration")
        for width in WIDTHS:
            page.set_viewport_size({"width": width, "height": HEIGHT})
            for name in ("calendar", "attendance", "travel", "expense", "export"):
                tab(page, name)
                page.locator("#app").wait_for(state="visible")
                check_width(page, width, name, checks)
                if name == "calendar" and width < 760:
                    for button in page.locator("#daypanel .actionicon").all():
                        if button.is_visible():
                            box = button.bounding_box()
                            assert box["height"] >= 44 and box["width"] >= 44, (width, box)
                    checks.append(f"{width}px calendar touch targets")
                if name == "attendance":
                    expect(page.locator(f'.timeline-row [data-id="a:{date}"][data-action="edit"]')).to_be_visible()
                    if width >= 1024:
                        expect(page.locator(".pc-timeline-head").first).to_be_visible()
                        expect(page.locator(".pc-timeline-cell").filter(has_text="Responsive test")).to_be_visible()
                if name == "export":
                    expect(page.locator("#export-submit")).to_be_visible()
                if width in (390, 1440):
                    page.screenshot(path=str(OUT / f"{width}-{name}.png"))
            open_settings(page, width)
            check_width(page, width, "settings", checks)
            page.locator('[data-setting-key="input"] > summary').click()
            check_width(page, width, "settings-open", checks)
            page.locator('[data-setting-key="input"] > summary').click()
        page.set_viewport_size({"width":1440,"height":HEIGHT})
        tab(page, "attendance")
        page.locator("#search").fill("Responsive test")
        expect(page.locator(".timeline-row")).to_have_count(1)
        page.locator(".timeline-row .rowcheck").check()
        expect(page.locator('[data-action="bulk-edit"]')).to_be_visible()
        page.set_viewport_size({"width":390,"height":HEIGHT})
        expect(page.locator("#search")).to_have_value("Responsive test")
        expect(page.locator(".timeline-row .rowcheck")).to_be_checked()
        page.locator('[data-action="clear-selection"]').click()
        checks.append("search and bulk selection survive resize")
        tab(page,"export")
        page.locator('[data-action="export-range"][data-range="current"]').click()
        page.locator("#raw-export summary").click()
        page.locator("#export-preview").click()
        expect(page.locator(".export-preview-scroll")).to_be_visible()
        page.set_viewport_size({"width":1440,"height":HEIGHT})
        expect(page.locator(".export-preview-scroll")).to_be_visible()
        assert page.locator("#dialog").bounding_box()["width"] > 900
        page.locator("#dialog .dialoghead [data-action='close']").click()
        with page.expect_download() as info:
            page.locator("#raw-submit").click()
        download = info.value
        assert download.suggested_filename.endswith(".xlsx")
        with zipfile.ZipFile(download.path()) as workbook:
            assert workbook.testzip() is None
            sheetfiles = sorted(n for n in workbook.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            assert len(sheetfiles) == 3, sheetfiles
            for filename in sheetfiles:
                ET.fromstring(workbook.read(filename))
            content = b" ".join(workbook.read(n) for n in sheetfiles)
            assert b"Responsive test" in content and b"Test expense" in content
        checks.append("Excel preview and actual three-sheet XLSX download")
        with page.expect_download() as info:
            page.locator('[data-action="backup"]').click()
        payload = json.loads(Path(info.value.path()).read_text(encoding="utf-8"))
        assert len(payload["records"]) == 3
        checks.append("JSON backup actual download")
        page.reload()
        expect(page.locator('#daypanel [data-action="edit"][data-id^="a:"]')).to_be_visible()
        tab(page,"attendance")
        expect(page.locator(".pc-timeline-cell").filter(has_text="Responsive test")).to_be_visible()
        checks.append("saved data survives page reload")
        tab(page,"export")
        page.on("dialog", lambda dialog: dialog.accept())
        page.reload()
        page.set_viewport_size({"width":390,"height":HEIGHT})
        page.evaluate("""() => {month='2032-03';selected='2032-03-01';active='calendar';render()}""")
        for date in ('2032-03-01','2032-03-03'):
            page.evaluate("(day)=>{selected=day;render()}",date)
            page.locator('#daypanel [data-action="add"][data-kind="attendance"]').click()
            editor.locator('[name="type"]').select_option("出張勤務")
            editor.locator('[data-action="editor-preset"]').click()
            editor.locator('[name="tripName"]').fill("March test")
            if date.endswith("01"):
                for key,val in dict(destination="City",site="Venue",purpose="Setup",activity="Install",recipient="Manager",hotel0="Hotel",in0="2032-03-01",out0="2032-03-03",cost0="16000",rate="2000",advance="1000").items():
                    editor.locator('[name="bt_'+key+'"]').fill(val)
            else:
                expect(editor.locator('[name="bt_hotel0"]')).to_have_value("Hotel")
                expect(editor.locator("#duty-total")).to_contain_text("4,000")
            expect(editor.locator("#calculated")).to_have_text("8h")
            save_editor(page)
        page.locator('#daypanel [data-action="add"][data-kind="travel"]').click()
        expect(editor.locator('[name="tripName"]')).to_have_value("March test")
        editor.locator('[name="from"]').fill("Station A")
        editor.locator('[name="to"]').fill("Station B")
        editor.locator('[name="trip"]').select_option("片道")
        editor.locator('[name="unitFare"]').fill("500")
        save_editor(page)
        page.reload()
        page.evaluate("""() => {month='2032-03';selected='2032-03-03';active='calendar';render()}""")
        assert page.evaluate("""() => {
            const range=monthBounds(month),v={companyName:'Example',claimant:'Worker',settlementDate:range.to,workMonth:month,holidays:'',paidOpen:'0',compOpen:'0'};
            const a=records('attendance',month);
            const jobs=batchReports(range,['work','fare','trip'],v).jobs;
            return a.length===2 && a.every(r=>attendanceCalc(cleanRecord(r).data)===480) &&
                jobs.length===2 && jobs[0].pages[0].values.G48.value===16/24 &&
                jobs[1].pages[0].values.D38.value===19500;
        }""")
        page.locator('[data-action="duty-report"]').click()
        form=page.locator("#companysettlementform")
        expect(form.locator('[name="tripName"]')).to_have_value("March test")
        form.locator('[name="claimant"]').fill("Worker")
        with page.expect_download() as info:
            form.locator('[data-action="company-export"]').click()
        with zipfile.ZipFile(info.value.path()) as archive:
            sheet=ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            for cell,value in dict(B36="2",C36="2000",E36="4000",P26="500",P32="16000",K36="1000",D38="19500").items():
                assert sheet.find('.//{*}c[@r="'+cell+'"]/{*}v').text==value,cell
            for cell,value in dict(C30="Hotel",D8="City",D11="Venue / Install").items():
                assert sheet.find('.//{*}c[@r="'+cell+'"]/{*}is/{*}t').text==value,cell
        checks.append("Trip attendance, allowance days, lodging, transport, advance and XLSX")
        print(checks[-1],flush=True)
        page.reload()
        tab(page,"export")
        page.evaluate("""() => {
            const fixed=makeRecord('attendance','2026-12-08',defaultAttendance());
            db.records[fixed.id]=fixed;
            for(let i=0;i<10;i++){
                const r=makeRecord('travel',i?'2027-01-01':'2026-12-31',{...defaultData('travel'),from:'Origin',to:'Destination',unitFare:500,trip:'片道',tripName:'Sample'});
                db.records[r.id]=r;
            }
            render();
        }""")
        for width in (390,1440):
            page.set_viewport_size({"width":width,"height":HEIGHT})
            page.locator('#companysettlementform [name="claimant"]').fill("Test")
            page.locator('#companysettlementform [name="companyName"]').fill("Example")
            for action in ("work-export","company-export"):
                with page.expect_download() as info:
                    page.locator('[data-action="'+action+'"]').click()
                with zipfile.ZipFile(info.value.path()) as z:
                    assert z.testzip() is None
                    assert "xl/sharedStrings.xml" not in z.namelist()
                    for entry in z.namelist():
                        ET.fromstring(z.read(entry))
                    assert b"Print_Area" in z.read("xl/workbook.xml")
                    assert b"Test" in z.read("xl/worksheets/sheet1.xml")
                    if action=="work-export":
                        sheet=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
                        assert "水色" in "".join(sheet.find('.//{*}c[@r="O17"]').itertext())
                        assert sheet.find('.//{*}c[@r="G17"]/{*}f') is not None
                    else:
                        ref=ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
                        assert ref.find('.//{*}c[@r="B30"]/{*}f').text=="SUM(G30:I30)"
            form=page.locator("#companysettlementform")
            form.locator('[name="tripName"]').select_option("Sample")
            for field in ("recipient","destination","purpose","activity"):
                form.locator('[name="'+field+'"]').fill("Sample")
            with page.expect_download() as info:
                form.locator('[data-action="company-export"]').click()
            with zipfile.ZipFile(info.value.path()) as z:
                assert z.testzip() is None
                for i,expected in [(1,"4500"),(2,"500")]:
                    doc=ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))
                    runs=doc.findall('.//{*}c[@r="B6"]/{*}is/{*}r')
                    assert len(runs)==2 and runs[0].find('{*}rPr/{*}u') is not None
                    assert runs[0].find('{*}t').text=="『Sample』"
                    assert runs[1].find('{*}t').text=="出張について、下記の通り報告致します。"
                    assert doc.find('.//{*}c[@r="D38"]/{*}v').text==expected
            form.locator('[name="tripName"]').select_option("")
        page.locator("#exportform [name=from]").fill("2026-12-01")
        page.locator("#exportform [name=to]").fill("2026-12-31")
        form.locator('[name="tripName"]').select_option("Sample")
        for field in ("recipient","destination","purpose","activity"):
            form.locator('[name="'+field+'"]').fill("Sample")
        emitted=[]
        page.on("download",lambda d: emitted.append(d.suggested_filename))
        page.locator("#export-submit").click()
        expect(page.locator("#batch-files button").filter(has_text="出張旅費精算書")).to_have_count(1)
        download_zip=page.locator("#batch-files a[download]")
        expect(download_zip).to_be_visible()
        print("Batch downloads",emitted,errors,flush=True)
        with page.expect_download(predicate=lambda d: d.suggested_filename.endswith(".zip"),timeout=10000) as info:
            download_zip.click()
            expect(page.locator("#batch-error")).to_be_empty()
            print("ZIP link",download_zip.get_attribute("href"),emitted,errors,flush=True)
        with zipfile.ZipFile(info.value.path()) as archive:
            assert archive.testzip() is None
            assert all(n.endswith(".xlsx") for n in archive.namelist())
            trip=[name for name in archive.namelist() if name.startswith("出張旅費精算書")]
            assert len(trip)==1
            with zipfile.ZipFile(io.BytesIO(archive.read(trip[0]))) as x:
                assert "xl/worksheets/sheet2.xml" in x.namelist()
        page.locator("[name=batchMonth]").fill("2028-02")
        expect(page.locator("#exportform [name=to]")).to_have_value("2028-02-29")
        expect(form.locator("[name=workMonth]")).to_have_value("2028-02")
        checks.append("Company workbook downloads and batch export")
        # Exercise real forms, using only the isolated local test account.
        assert not errors, errors
        print(json.dumps({"passed": len(checks), "checks": checks}, ensure_ascii=False, indent=2))
    except Exception:
        page.screenshot(path=str(OUT / "failure.png"), full_page=True)
        raise
    finally:
        context.close()

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--chromium", default=None, help="Optional system Chromium executable")
    args = parser.parse_args()
    OUT.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer(("127.0.0.1",0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        with sync_playwright() as p:
            opts = {"headless": True}
            if args.chromium:
                opts["executable_path"] = args.chromium
            browser = p.chromium.launch(**opts)
            try:
                run(browser, f"http://127.0.0.1:{server.server_port}")
            finally:
                browser.close()
    finally:
        server.shutdown()
