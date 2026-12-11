"""NB-45 UI test (?mock=1&shot=atera-data, in memory): the manual 'Send welcome email' button. Headless Chrome via Playwright.
Checks: button is there, click opens a confirm dialog naming the recipient, Cancel opens nothing and logs nothing, Confirm hands a mailto: with the
right recipient/subject/body to the mail app and logs ONE event, a scripted (untrusted) submit does nothing, and nothing fires on its own.
Usage: python3 tests/ui_test_welcome_email.py [BASE_URL] [SHOT_PATH]   (default: local http.server on the repo)"""
import sys, subprocess, urllib.parse
sys.path.insert(0, '/workspace/onboarding/tools/.venv-ui/lib/python3.13/site-packages')
from playwright.sync_api import sync_playwright
import pathlib
ROOT = pathlib.Path(__file__).resolve().parent.parent
BASE = sys.argv[1] if len(sys.argv) > 1 else None
SHOT = sys.argv[2] if len(sys.argv) > 2 else '/workspace/onboarding/shots/welcome-email-button.png'
srv = None
if not BASE:
    srv = subprocess.Popen([sys.executable, '-m', 'http.server', '8915', '--bind', '127.0.0.1'], cwd=str(ROOT), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); BASE = 'http://127.0.0.1:8915/'
fails = []; errs = []
def ok(n, c, x=''): print(('PASS ' if c else 'FAIL ') + n, '' if c else x); (not c) and fails.append(n)
try:
  with sync_playwright() as p:
    br = p.chromium.launch(executable_path='/usr/bin/google-chrome', headless=True, args=['--no-sandbox'])
    ctx = br.new_context(viewport={'width': 1280, 'height': 1000})
    if '127.0.0.1' not in BASE:   # the live site ships with test mode off: serve the LIVE app files, with only config.js flipped to allow ?mock=1 (in-memory sample data, no sign-in, no SharePoint)
        ctx.route('**/config.js*', lambda r: r.fulfill(response=r.fetch(), body=r.fetch().text().replace('allowMock: false', 'allowMock: true')))
    pg = ctx.new_page()
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(BASE + '?mock=1&shot=atera-data', wait_until='networkidle'); pg.wait_for_selector('#setup', state='attached'); pg.wait_for_timeout(800)
    pg.evaluate("window.__mails = []; window.openMailto = u => window.__mails.push(u); window.__ev0 = S.store.db.events.length; document.querySelector('#setup').open = true")
    btn = pg.locator('button[data-welcome]')
    ok('Send welcome email button is on the client page (Client & agreement, under the contact fields)', btn.count() == 1 and btn.is_visible() and btn.is_enabled() and 'Send welcome email' in btn.inner_text())
    ok('nothing happened on its own: no dialog, no mail, no event', not pg.locator('#weDialog').evaluate('d => d.open') and pg.evaluate('window.__mails.length') == 0 and pg.evaluate('S.store.db.events.length') == pg.evaluate('window.__ev0'))
    btn.scroll_into_view_if_needed(); btn.click(); pg.wait_for_timeout(300)
    d = pg.locator('#weDialog')
    ok('click opens the confirm dialog, and it names the recipient email', d.evaluate('d => d.open') and 'dana@brightwater.example' in d.inner_text(), d.inner_text()[:300])
    ok('click alone sent nothing', pg.evaluate('window.__mails.length') == 0)
    d.screenshot(path=SHOT.replace('.png', '-dialog.png'))
    pg.screenshot(path=SHOT)
    pg.locator('#weCancel').click(); pg.wait_for_timeout(200)
    ok('Cancel closes it: no mail app, no event', not d.evaluate('d => d.open') and pg.evaluate('window.__mails.length') == 0 and pg.evaluate('S.store.db.events.length') == pg.evaluate('window.__ev0'))
    btn.click(); pg.wait_for_timeout(200)
    pg.evaluate("document.querySelector('#weForm').dispatchEvent(new Event('submit', {cancelable: true}))"); pg.wait_for_timeout(300)   # a script, not a person
    ok('a scripted (untrusted) submit does nothing', pg.evaluate('window.__mails.length') == 0 and pg.evaluate('S.store.db.events.length') == pg.evaluate('window.__ev0'))
    pg.locator('#weGo').click(); pg.wait_for_timeout(600)
    mails = pg.evaluate('window.__mails'); u = mails[0] if mails else ''
    q = urllib.parse.urlparse(u); qs = urllib.parse.parse_qs(q.query)
    # the nc-1.1 template is long: like the step's own 'Open in mail app', a mailto over ~1800 chars carries subject only and the body is copied to the clipboard
    ok('Confirm hands ONE mailto to the person\'s mail app: recipient and subject prefilled (body inline, or copied when long)', len(mails) == 1 and urllib.parse.unquote(q.path) == 'dana@brightwater.example' and qs.get('subject') and 'Welcome' in qs['subject'][0] and (('Hello' in (qs.get('body') or [''])[0]) or 'long' in pg.inner_text('#toast, .toast')), u[:200])
    ev = pg.evaluate("S.store.db.events.slice(window.__ev0).map(e => e.what)")
    ok('exactly one event logged: who clicked and which address, mailto only', len(ev) == 1 and 'welcome email' in ev[0] and 'dana@brightwater.example' in ev[0] and 'nothing was sent' in ev[0], ev)
    ok('dialog closed after confirm', not d.evaluate('d => d.open'))
    pg2 = ctx.new_page(); pg2.goto(BASE + '?mock=1&shot=atera-data', wait_until='networkidle'); pg2.wait_for_selector('#setup', state='attached'); pg2.wait_for_timeout(1500)
    pg2.evaluate("window.__mails = []; window.openMailto = u => window.__mails.push(u); 0"); pg2.wait_for_timeout(5000)
    ok('5 s later, still nothing sent without a click', pg2.evaluate('window.__mails.length') == 0, pg2.evaluate('JSON.stringify(window.__mails)'))
    ok('no page errors', not errs, errs[:3])
finally:
    if srv: srv.terminate()
print('FAILED:' if fails else 'ALL PASSED', fails); sys.exit(1 if fails else 0)
