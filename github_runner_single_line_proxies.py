"""Headless adapter: supplies GitHub Actions inputs to the original Tester."""
import csv
import os
import re
import threading
from pathlib import Path

if os.getenv('AOT_AUTHORIZED_TEST') != 'YES':
    raise SystemExit('Authorization confirmation is required.')

url = os.getenv('AOT_STORE_URL', '').strip()
if not url.startswith(('https://', 'http://')):
    raise SystemExit('AOT_STORE_URL must be a full http(s) URL.')

try:
    order_count = int(os.getenv('AOT_ORDER_COUNT', '1'))
except ValueError:
    raise SystemExit('AOT_ORDER_COUNT must be an integer from 1 to 1000.')
if not 1 <= order_count <= 1000:
    raise SystemExit('AOT_ORDER_COUNT must be between 1 and 1000.')

try:
    delay = int(os.getenv('AOT_DELAY_SECONDS', '15'))
except ValueError:
    raise SystemExit('AOT_DELAY_SECONDS must be an integer from 0 to 3600.')
if not 0 <= delay <= 3600:
    raise SystemExit('AOT_DELAY_SECONDS must be between 0 and 3600.')

# Accept proxies pasted in one line OR on separate lines.
# Split immediately before each proxy scheme, so pressing Enter is not required.
raw_proxy_text = os.getenv('AOT_PROXY_POOL', '').strip()
proxy_entries = [
    item.strip().strip(',;')
    for item in re.split(r'(?=(?:https?|socks[45])://)', raw_proxy_text, flags=re.IGNORECASE)
    if item.strip().strip(',;')
]
valid_proxy_entries = []
for entry in proxy_entries:
    try:
        from urllib.parse import urlsplit
        parsed = urlsplit(entry)
        if parsed.scheme.lower() not in ('http', 'https', 'socks4', 'socks5'):
            raise ValueError()
        if not parsed.hostname or parsed.port is None or not (1 <= parsed.port <= 65535):
            raise ValueError()
        valid_proxy_entries.append(entry)
    except Exception:
        raise SystemExit(
            'Invalid proxy entry detected. Check that every proxy has a scheme, host, and valid port. '
            'Proxy values are not printed to protect credentials.'
        )
proxy_text_for_app = '\\n'.join(valid_proxy_entries)
from tkinter import Tk, messagebox
from app import Tester

root = Tk()
root.withdraw()
app = Tester(root)
app.url.set(url)
app.data_mode.set('auto')
app.max_orders.set(order_count)
app.delay.set(delay)
app.random_rows.set(False)
app.headless.set(True)
app.authorized.set(True)
if proxy_text_for_app:
    app.proxy_text.insert('1.0', proxy_text_for_app)

lock = threading.Lock()
log_file = Path('github-run.log')
def log(msg):
    with lock:
        with log_file.open('a', encoding='utf-8') as f:
            f.write(str(msg) + '\n')
    print(msg, flush=True)

app.write = log
messagebox.askyesno = lambda *a, **k: True
messagebox.showwarning = lambda *a, **k: print('WARNING:', a, flush=True)
messagebox.showerror = lambda *a, **k: print('ERROR:', a, flush=True)
log(f'Starting original Tester: max {order_count} test orders; delay {delay}s; proxy entries {len(valid_proxy_entries)}.')
app.start()
if not app.running:
    root.destroy()
    raise SystemExit('Tester did not start; inspect github-run.log.')

def poll():
    if app.running:
        root.after(500, poll)
        return
    if app.report:
        with open('auto_order_test_report.csv', 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.DictWriter(f, fieldnames=list(app.report[0].keys()))
            writer.writeheader()
            writer.writerows(app.report)
        log(f'Saved {len(app.report)} report row(s).')
    else:
        log('No report rows were produced.')
    root.destroy()

root.after(500, poll)
root.mainloop()
