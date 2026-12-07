"""GitHub Actions adapter for the unchanged original Auto Order Tester.

The checkout engine, retry policy, row handling and browser actions live in app.py.
This file only maps workflow inputs to the existing Tester UI variables.
"""
import csv
import os
import sys
import threading
import time
from pathlib import Path


def required_env(name):
    value = os.getenv(name, '').strip()
    if not value:
        raise SystemExit(f'Missing required workflow input: {name}')
    return value

if os.getenv('AOT_AUTHORIZED_TEST') != 'YES':
    raise SystemExit('Authorization confirmation is required (YES).')

store_url = required_env('AOT_STORE_URL')
if not store_url.startswith(('https://', 'http://')):
    raise SystemExit('Store URL must begin with http:// or https://')

try:
    order_count = int(os.getenv('AOT_ORDER_COUNT', '1'))
    delay_seconds = int(os.getenv('AOT_DELAY_SECONDS', '15'))
except ValueError:
    raise SystemExit('Order count and delay must be whole numbers.')
if not 1 <= order_count <= 1000:
    raise SystemExit('Order count must be between 1 and 1000.')
if not 0 <= delay_seconds <= 3600:
    raise SystemExit('Delay must be between 0 and 3600 seconds.')

mode = os.getenv('AOT_DATA_MODE', 'auto').strip().lower()
if mode not in ('auto', 'excel'):
    raise SystemExit('Data mode must be auto or excel.')

# Tk widgets are used by the original application. GitHub installs Xvfb and
# starts this adapter under xvfb-run; the original browser is forced headless.
from tkinter import Tk, messagebox
import app as original

root = Tk()
root.withdraw()
tester = original.Tester(root)
tester.url.set(store_url)
tester.data_mode.set(mode)
tester.max_orders.set(order_count)
tester.delay.set(delay_seconds)
tester.random_rows.set(False)
tester.headless.set(True)  # fixed on; not exposed as a workflow option
# The workflow has an explicit authorization choice and the original final
# confirmation is acknowledged here only after that choice is checked above.
tester.authorized.set(True)

proxy_text = os.getenv('AOT_PROXY_POOL', '')
if proxy_text.strip():
    tester.proxy_text.insert('1.0', proxy_text)

if mode == 'excel':
    data_path = Path(required_env('AOT_DATA_FILE')).expanduser()
    if not data_path.is_file():
        raise SystemExit(f'Data file does not exist in the checked-out repository: {data_path}')
    if data_path.suffix.lower() not in ('.csv', '.xlsx', '.xlsm'):
        raise SystemExit('Data file must be .csv, .xlsx, or .xlsm')
    tester.rows = [original.canonical(row) for row in original.load_rows(data_path)]
    tester.rows = [row for row in tester.rows if any(row.values())]
    tester.file_label.set(f'{data_path.name} — {len(tester.rows)} rows')

log_lock = threading.Lock()
log_path = Path('github-run.log')

def write_log(message):
    line = f'[{time.strftime("%H:%M:%S")}] {message}'
    with log_lock:
        with log_path.open('a', encoding='utf-8') as handle:
            handle.write(line + '\n')
    print(line, flush=True)

# Replace only the GUI presentation of log messages; no checkout method changes.
tester.write = write_log
messagebox.askyesno = lambda *args, **kwargs: True
messagebox.showwarning = lambda *args, **kwargs: write_log('WARNING: ' + str(args[1] if len(args) > 1 else args))
messagebox.showerror = lambda *args, **kwargs: write_log('ERROR: ' + str(args[1] if len(args) > 1 else args))

write_log(f'Launching original Tester v19.6.19; mode={mode}; maximum_rows={order_count}; delay={delay_seconds}s; headless=ON.')
if mode == 'excel':
    write_log(f'Loaded {len(tester.rows)} imported data rows from {data_path}.')

# Existing start() and run_batch() execute the original validation, retry,
# duplicate filtering, checkout, result classification and stop rules unchanged.
tester.start()
if not tester.running:
    root.destroy()
    raise SystemExit('Original Tester did not start; inspect github-run.log.')

def poll_completion():
    if tester.running:
        root.after(500, poll_completion)
        return
    if tester.report:
        report_path = Path('auto_order_test_report.csv')
        with report_path.open('w', newline='', encoding='utf-8-sig') as handle:
            writer = csv.DictWriter(handle, fieldnames=list(tester.report[0].keys()))
            writer.writeheader()
            writer.writerows(tester.report)
        write_log(f'Saved {len(tester.report)} attempt result(s) to {report_path}.')
    else:
        write_log('The original tester produced no attempt report rows.')
    root.destroy()

root.after(500, poll_completion)
root.mainloop()
