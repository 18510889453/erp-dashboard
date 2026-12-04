"""Browser regression on a local Streamlit server with stub market providers."""
import os
from pathlib import Path
import socket
import subprocess
import sys
import time
from urllib import error, request

import pytest

from test_query_state import PROVIDERS, SOURCE


@pytest.fixture
def browser_app(tmp_path):
    if os.getenv("ERP_RUN_BROWSER_TESTS") != "1":
        pytest.skip("set ERP_RUN_BROWSER_TESTS=1 after installing Playwright Chromium")
    script = tmp_path / "app.py"
    providers = PROVIDERS.replace(
        "def finance_fetch(code, full=False):",
        "def finance_fetch(code, full=False):\n    time.sleep(1.5)",
    )
    script.write_text(SOURCE.replace("\nNAV =", "\n" + providers + "\nNAV ="), encoding="utf-8")
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = str(sock.getsockname()[1])
    base = f"http://127.0.0.1:{port}"
    with (tmp_path / "streamlit.log").open("w") as log:
        proc = subprocess.Popen([
            sys.executable, "-m", "streamlit", "run", str(script),
            "--server.headless=true", "--server.address=127.0.0.1", f"--server.port={port}",
            "--browser.gatherUsageStats=false",
        ], cwd=Path(__file__).resolve().parent,
            env={**os.environ, "ERP_DB_PATH": str(tmp_path / "history.sqlite3")}, stdout=log, stderr=log)
        try:
            for _ in range(100):
                try:
                    with request.urlopen(base + "/_stcore/health", timeout=1) as response:
                        if response.status == 200:
                            break
                except (error.URLError, TimeoutError):
                    if proc.poll() is not None:
                        break
                    time.sleep(.1)
            else:
                pytest.fail("isolated Streamlit health check timed out")
            assert proc.poll() is None, (tmp_path / "streamlit.log").read_text()
            yield base
        finally:
            if proc.poll() is None:
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except subprocess.TimeoutExpired:
                    proc.kill()
                    proc.wait()


def test_browser_stock_market_and_parallel_session(browser_app):
    from playwright.sync_api import expect, sync_playwright

    with sync_playwright() as playwright:
        binary = os.getenv("ERP_CHROMIUM_EXECUTABLE")
        launch_options = {"executable_path": binary, "args": ["--no-sandbox"]} if binary else {}
        browser = playwright.chromium.launch(**launch_options)
        first = browser.new_context().new_page()
        second = browser.new_context().new_page()

        def heading(page, name):
            return page.get_by_role("heading", name=name, exact=True)

        def query(page, code):
            field = page.get_by_role("textbox", name="🔍 搜索股票名称或代码")
            field.fill(code)
            field.press("Enter")
            expect(page.get_by_text("请确认代码、复权及查询模式后提交；旧结果已失效。")).to_be_visible()
            page.get_by_role("button", name="🔍 提交个股查询").click()

        for page, code in ((first, "600519"), (second, "600036")):
            page.goto(browser_app)
            page.get_by_role("button", name="😋 股票选择 ▾").click()
            query(page, code)
            expect(heading(page, f"当前结果：{code}")).to_be_visible()
        # Check the transition itself, not only the settled target.
        first.evaluate("""() => {
          window.__mixed = false;
          const visible = el => el.getClientRects().length &&
            el.checkVisibility({opacityProperty:true,visibilityProperty:true});
          const watch = () => {
            const headings = [...document.querySelectorAll('h3,h4')].filter(visible)
              .map(el => el.textContent);
            if (headings.some(s => s.includes('当前结果：上证指数')) &&
                headings.some(s => s.includes('600519'))) window.__mixed = true;
            requestAnimationFrame(watch);
          };
          requestAnimationFrame(watch);
        }""")
        first.get_by_role("button", name="🤗 大盘", exact=True).click()
        expect(heading(first, "当前结果：上证指数")).to_be_visible()
        expect(heading(first, "当前结果：600519")).to_have_count(0)
        assert first.evaluate("window.__mixed") is False
        expect(heading(second, "当前结果：600036")).to_be_visible()
        assert first.get_by_role("button", name="Download as CSV").count() == 0
        query(second, "999999")
        expect(second.get_by_text("查询失败：请核对证券代码。", exact=False)).to_be_visible()
        expect(second.get_by_text("该测试证券无可用数据", exact=False)).to_have_count(0)
        expect(heading(second, "当前结果：600036")).to_have_count(0)
        expect(heading(first, "当前结果：上证指数")).to_be_visible()
        browser.close()


def test_browser_switch_while_financial_report_is_loading(browser_app):
    from playwright.sync_api import expect, sync_playwright

    with sync_playwright() as playwright:
        binary = os.getenv("ERP_CHROMIUM_EXECUTABLE")
        launch_options = {"executable_path": binary, "args": ["--no-sandbox"]} if binary else {}
        browser = playwright.chromium.launch(**launch_options)
        page = browser.new_page()
        page.goto(browser_app)
        page.get_by_role("button", name="😋 股票选择 ▾").click()
        field = page.get_by_role("textbox", name="🔍 搜索股票名称或代码")
        submit = page.get_by_role("button", name="🔍 提交个股查询")

        def select(code):
            field.fill(code)
            field.press("Enter")
            expect(page.get_by_text("请确认代码、复权及查询模式后提交；旧结果已失效。")).to_be_visible()
            submit.click()
            expect(page.get_by_role("heading", name=f"当前结果：{code}", exact=True)).to_be_visible()

        select("603773")
        page.get_by_text("加载真实财报（按需查询）", exact=True).click()
        expect(page.get_by_text("正在读取财报（缓存或数据接口），完成后显示来源及缺项")).to_be_visible()
        select("600519")
        expect(page.get_by_text("财报证券：603773", exact=True)).to_have_count(0)
        expect(page.get_by_role("heading", name="公司基本面分析 · 603773")).to_have_count(0)
        expect(page.get_by_role("heading", name="当前结果：603773", exact=True)).to_have_count(0)
        expect(page.get_by_text("正在读取财报（缓存或数据接口），完成后显示来源及缺项")).to_have_count(0)
        browser.close()


@pytest.mark.parametrize("embedded", [False, True], ids=["direct", "embedded"])
def test_download_matches_active_request(browser_app, embedded):
    import pandas as pd
    from playwright.sync_api import expect, sync_playwright

    with sync_playwright() as playwright:
        binary = os.getenv("ERP_CHROMIUM_EXECUTABLE")
        options = {"executable_path": binary, "args": ["--no-sandbox"]} if binary else {}
        browser = playwright.chromium.launch(**options)
        page = browser.new_page(accept_downloads=True)
        app = page
        if embedded:
            wrapper = browser_app + "/test-host"
            permissions = ("allow-forms allow-modals allow-popups allow-popups-to-escape-sandbox "
                           "allow-same-origin allow-scripts allow-downloads")
            page.route(wrapper, lambda route: route.fulfill(
                content_type="text/html",
                body=(f'<iframe title="streamlitApp" sandbox="{permissions}" '
                      f'src="{browser_app}" style="width:100%;height:95vh"></iframe>'),
            ))
            page.goto(wrapper)
            app = page.frame_locator('iframe[title="streamlitApp"]')
        else:
            page.goto(browser_app)
        app.get_by_role("button", name="😋 股票选择 ▾").click()
        field = app.get_by_role("textbox", name="🔍 搜索股票名称或代码")
        field.fill("600519")
        field.press("Enter")
        expect(app.get_by_text("请确认代码、复权及查询模式后提交；旧结果已失效。")).to_be_visible()
        app.get_by_role("button", name="🔍 提交个股查询").click()
        header = app.get_by_text("数据集：600519｜请求编号：", exact=False)
        expect(header).to_be_visible()
        request_id = header.inner_text().split("请求编号：")[1].split("｜")[0]
        app.get_by_text("导出数据", exact=True).click()

        for label, reader in (
            ("CSV", pd.read_csv), ("Excel", pd.read_excel), ("Excel", pd.read_excel)
        ):
            app.get_by_role("button", name=f"下载 {label}", exact=True).click()
            with page.expect_download() as download:
                app.get_by_role("button", name="保存文件", exact=True).click()
            data = reader(download.value.path())
            assert set(data["请求编号"]) == {request_id}
            assert set(data["数据集"]) == {"stock:600519"}
            assert data.iloc[-1]["close"] == 1400.
            assert data.iloc[-1]["erp"] == 8.
            assert pd.to_datetime(data["日期"]).is_monotonic_increasing

        app.get_by_role("button", name="下载 Excel", exact=True).click()
        pending_save = app.get_by_role("button", name="保存文件", exact=True)
        expect(pending_save).to_be_enabled()
        field.fill("603773")
        field.press("Enter")
        expect(app.get_by_text("请确认代码、复权及查询模式后提交；旧结果已失效。")).to_be_visible()
        expect(pending_save).to_have_count(0)
        expect(app.get_by_role("button", name="下载 CSV", exact=True)).to_have_count(0)
        expect(app.get_by_role("button", name="下载 Excel", exact=True)).to_have_count(0)

        app.get_by_role("button", name="🤗 大盘", exact=True).click()
        market = app.get_by_text("数据集：market:000985｜请求编号：", exact=False)
        expect(market).to_be_visible()
        market_request = market.inner_text().split("请求编号：")[1].split("｜")[0]
        app.get_by_text("导出数据", exact=True).click()
        for label, reader in (("CSV", pd.read_csv), ("Excel", pd.read_excel)):
            app.get_by_role("button", name=f"下载 {label}", exact=True).click()
            with page.expect_download() as download:
                app.get_by_role("button", name="保存文件", exact=True).click()
            market_data = reader(download.value.path())
            assert set(market_data["数据集"]) == {"market:000985"}
            assert set(market_data["请求编号"]) == {market_request}
            assert market_request != request_id
            assert market_data.iloc[-1]["close"] == 3600.
            assert market_data.iloc[-1]["erp"] == 8.
        browser.close()


def test_batch_export_uses_current_batch(browser_app):
    import pandas as pd
    from playwright.sync_api import expect, sync_playwright

    with sync_playwright() as playwright:
        binary = os.getenv("ERP_CHROMIUM_EXECUTABLE")
        options = {"executable_path": binary, "args": ["--no-sandbox"]} if binary else {}
        browser = playwright.chromium.launch(**options)
        page = browser.new_page(accept_downloads=True)
        page.goto(browser_app)
        page.get_by_role("button", name="😋 股票选择 ▾").click()
        page.get_by_role("button", name="🐰 批量导入").click()
        field = page.get_by_role("textbox", name="粘贴股票代码（每批最多20只）")
        start = page.get_by_role("button", name="🔍 开始查询")
        caption = page.get_by_text("批次编号：", exact=False)
        save = page.get_by_role("button", name="保存文件", exact=True)

        def edit(value):
            field.fill(value)
            field.press("Tab")
            expect(caption).to_have_count(0)

        edit("600519\n600036")
        start.click()
        expect(caption).to_be_visible()
        first = caption.inner_text().split("：")[1].split("｜")[0]
        for label, reader in (("CSV", pd.read_csv), ("Excel", pd.read_excel)):
            page.get_by_role("button", name=f"下载 {label}", exact=True).click()
            with page.expect_download() as download:
                save.click()
            result = reader(download.value.path(), dtype={"代码": str})
            assert set(result["批次编号"]) == {first}
            assert set(result["代码"]) == {"600519", "600036"}
            assert dict(zip(result["代码"], result["最新收盘价"])) == {"600519": 1400., "600036": 42.}

        page.get_by_role("button", name="下载 CSV", exact=True).click()
        expect(save).to_be_enabled()
        edit("603773")
        expect(save).to_have_count(0)
        expect(page.get_by_role("button", name="下载 CSV", exact=True)).to_have_count(0)
        start.click()
        expect(caption).to_be_visible()
        assert first not in caption.inner_text()
        browser.close()


def test_etf_and_index_exports_keep_price_types_separate(browser_app):
    import pandas as pd
    from playwright.sync_api import expect, sync_playwright

    with sync_playwright() as playwright:
        binary = os.getenv("ERP_CHROMIUM_EXECUTABLE")
        options = {"executable_path": binary, "args": ["--no-sandbox"]} if binary else {}
        browser = playwright.chromium.launch(**options)
        page = browser.new_page(accept_downloads=True)
        page.goto(browser_app)
        page.get_by_role("button", name="😋 股票选择 ▾").click()
        page.get_by_role("button", name="🧩 ETF与指数").click()
        field = page.get_by_role("textbox", name="六位证券代码")
        for kind, code, column, price in (
            ("etf", "512880", "基金收盘价", 1.25),
            ("idx", "000300", "指数收盘点位", 3700.),
        ):
            if kind == "idx":
                page.get_by_text("指数", exact=True).click()
                expect(field).to_have_value("")
                expect(page.get_by_text("数据集：idx:512880", exact=False)).to_have_count(0)
            field.fill(code)
            field.press("Enter")
            current = page.get_by_text(f"数据集：{kind}:{code}", exact=False)
            expect(current).to_be_visible()
            request_id = current.inner_text().split("请求编号：")[1].split("｜")[0]
            expect(page.get_by_text("指数估值暂不可用", exact=False)).to_be_visible()
            page.get_by_text("导出行情数据", exact=True).click()
            for label, reader in (("CSV", pd.read_csv), ("Excel", pd.read_excel)):
                page.get_by_role("button", name=f"下载 {label}", exact=True).click()
                with page.expect_download() as download:
                    page.get_by_role("button", name="保存文件", exact=True).click()
                data = reader(download.value.path())
                assert set(data["数据集"]) == {f"{kind}:{code}"}
                assert set(data["请求编号"]) == {request_id}
                assert data[column].iloc[-1] == price
                assert {"pe", "erp"}.isdisjoint(data.columns)
        browser.close()
