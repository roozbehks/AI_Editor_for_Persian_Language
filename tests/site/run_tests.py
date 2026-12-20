#!/usr/bin/env python3
"""Smoke tests for the project page (docs/index.html) in headless Chrome.

They open the built page, press «وارسی و اصلاح» so that the real fa_lint.py runs in Pyodide,
and compare what the page shows with what fa_lint.py gives in plain Python. They also open
a guide. Pyodide is served from the local npm copy instead of the CDN, so the slow part runs
offline; marked.js and JSZip still come from their CDN, and the guide check accepts the
page's own plain-text fallback when that CDN cannot be reached.

Setup (once), shared with the add-in tests:
    pip install playwright && playwright install chromium
    cd tests/addin && npm install
Run from the repository root:
    python3 tests/site/run_tests.py
Environment: PYODIDE_DIR (default tests/addin/node_modules/pyodide), CHROME (a Chrome or
Chromium binary; default: Playwright's own).
"""
import asyncio
import functools
import http.server
import json
import os
import socketserver
import sys
import threading

from playwright.async_api import async_playwright

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
PYODIDE = os.environ.get('PYODIDE_DIR', os.path.join(REPO, 'tests', 'addin', 'node_modules', 'pyodide'))
CHROME = os.environ.get('CHROME')
PYODIDE_CDN = 'https://cdn.jsdelivr.net/pyodide/v0.26.4/full/'

sys.path.insert(0, os.path.join(REPO, 'persian-writing', 'scripts'))
import fa_lint as F  # noqa: E402

ZW = '‌'
OWN_TEXT = 'اين كتاب ها را می خوانم و میروم . لازم به ذکر است که این کار زمان بر می باشد.'


class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a):
        pass


def serve():
    """Serve docs/ on a free local port, as GitHub Pages would."""
    handler = functools.partial(Quiet, directory=os.path.join(REPO, 'docs'))
    socketserver.TCPServer.allow_reuse_address = True
    httpd = socketserver.ThreadingTCPServer(('127.0.0.1', 0), handler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    return httpd, 'http://127.0.0.1:%d' % httpd.server_address[1]


class Run:
    def __init__(self):
        self.passed = 0
        self.failed = []

    def check(self, name, cond, detail=''):
        if cond:
            self.passed += 1
            print('  ok   ', name)
        else:
            self.failed.append(name)
            print('  FAIL ', name, '|', detail)


def expected(text, strict=False):
    """What the page should show for text: the same glue the page runs, in plain Python."""
    fixed, rest = F.fix_text(text, {}, strict)
    return fixed, [f[0] for f in rest]


async def run_check(page, text):
    await page.fill('#src', text)
    await page.click('#run')
    await page.wait_for_function("() => !document.querySelector('#run').disabled", timeout=180000)
    status = await page.inner_text('#status')
    fixed = await page.inner_text('#fixed')
    codes = await page.evaluate('''() => Array.from(document.querySelectorAll('#finds li')).map(li => li.className)''')
    return status, fixed, codes


async def main():
    if not os.path.exists(os.path.join(PYODIDE, 'pyodide.js')):
        sys.exit('Pyodide not found in %s (see the top of this file).' % PYODIDE)
    httpd, base = serve()
    t = Run()
    async with async_playwright() as p:
        kw = {'args': ['--no-sandbox']}
        if CHROME:
            kw['executable_path'] = CHROME
        browser = await p.chromium.launch(**kw)
        page = await browser.new_page()
        errors = []
        page.on('pageerror', lambda e: errors.append('PAGEERROR ' + str(e)))

        async def route(r):
            url = r.request.url
            if url.startswith(PYODIDE_CDN):
                local = os.path.join(PYODIDE, url[len(PYODIDE_CDN):].split('?')[0])
                if os.path.isfile(local):
                    await r.fulfill(path=local)
                else:
                    await r.fulfill(status=404, body='')
            elif 'fonts.googleapis.com' in url or 'fonts.gstatic.com' in url:
                await r.fulfill(status=200, body='', content_type='text/css')
            else:
                await r.continue_()
        await page.route('**/*', route)
        await page.goto(base + '/index.html')

        print('project page')
        sample = json.loads(await page.inner_text('#sample-result'))
        t.check('the built-in sample is shown before anything runs', await page.inner_text('#fixed') == sample['fixed'])

        src = await page.input_value('#src')
        status, fixed, levels = await run_check(page, src)
        want_fixed, want_codes = expected(src)
        t.check('fa_lint runs in the page', status == 'انجام شد.', status)
        t.check('the sample result matches fa_lint in Python', fixed == want_fixed and len(levels) == len(want_codes),
                '%d finds, Python %d' % (len(levels), len(want_codes)))
        t.check('the stored sample is up to date', sample['fixed'] == want_fixed and len(sample['rest']) == len(want_codes))

        status, fixed, levels = await run_check(page, OWN_TEXT)
        want_fixed, want_codes = expected(OWN_TEXT)
        t.check('a text of our own is fixed as fa_lint fixes it', fixed == want_fixed, fixed)
        t.check('and lists the same number of findings', len(levels) == len(want_codes), '%d vs %d' % (len(levels), len(want_codes)))
        t.check('Arabic letters and the half-space are corrected', 'ك' not in fixed and 'ي' not in fixed and 'می' + ZW + 'خوانم' in fixed, fixed)

        await page.locator('.guide').first.click()
        await page.wait_for_function("() => { const r = document.querySelector('#reader'); return !r.hidden && r.textContent.length > 500; }", timeout=30000)
        t.check('a guide opens in the page', 'باز نشد' not in await page.inner_text('#reader'))

        t.check('no script errors', not errors, '; '.join(errors))
        await browser.close()
    httpd.shutdown()
    print('\n%d passed, %d failed' % (t.passed, len(t.failed)))
    for name in t.failed:
        print('  failed:', name)
    sys.exit(1 if t.failed else 0)


if __name__ == '__main__':
    asyncio.run(main())
