"""Run the NXS site locally and keep it in sync automatically.

Start:  double-click "Start NXS site.bat"  (or: python run-site.py)
Stop:   close the window (or press Ctrl+C)

While it runs:
- The site is served at http://localhost:8080 (and on your Wi-Fi at http://<this PC's IP>:8080).
- Every few seconds it checks project-details/ for changes: the spreadsheet, and any image
  added, replaced or removed in the projects/ and partners/ folders. When something changes,
  it re-runs the sync, so a page refresh shows the update.
"""
import functools, http.server, os, socket, socketserver, threading, time, traceback, zipfile

import importlib.util

ROOT = os.path.dirname(os.path.abspath(__file__))
SITE = os.path.join(ROOT, 'site')
WATCH = os.path.join(ROOT, 'project-details')
PORT = 8080
CHECK_EVERY = 2      # seconds between checks
SETTLE = 1.5         # wait this long after a change, so half-copied files and Excel saves finish

spec = importlib.util.spec_from_file_location('sync_projects', os.path.join(ROOT, 'sync-projects.py'))
sync = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sync)

def snapshot():
    """Name, size and modified time of every file we care about."""
    state = {}
    for base, _, files in os.walk(WATCH):
        for f in files:
            if f.startswith('~$') or f.lower().endswith('.txt') or f.startswith('.'):
                continue                              # Excel lock files and folder notes
            p = os.path.join(base, f)
            try:
                st = os.stat(p)
                state[p] = (st.st_size, st.st_mtime)
            except OSError:
                pass
    return state

def run_sync(reason):
    for attempt in range(5):
        try:
            print(time.strftime('[%H:%M:%S]'), 'Change found:', reason)
            sync.main()
            print(time.strftime('[%H:%M:%S]'), 'Site updated. Refresh the page to see it.\n')
            return
        except (PermissionError, zipfile.BadZipFile, KeyError, EOFError):
            time.sleep(2)                              # file still being saved; try again
        except Exception:
            traceback.print_exc()
            return
    print('Could not read the spreadsheet. Save it again, or close and reopen Excel.\n')

def describe(old, new):
    added = [p for p in new if p not in old]
    removed = [p for p in old if p not in new]
    changed = [p for p in new if p in old and new[p] != old[p]]
    parts = []
    for label, items in (('added', added), ('changed', changed), ('removed', removed)):
        for p in items[:3]:
            parts.append(f'{os.path.relpath(p, WATCH)} {label}')
    more = len(added) + len(removed) + len(changed) - len(parts)
    return ', '.join(parts) + (f' (+{more} more)' if more > 0 else '')

def watch():
    last = snapshot()
    while True:
        time.sleep(CHECK_EVERY)
        now = snapshot()
        if now != last:
            time.sleep(SETTLE)
            now = snapshot()
            run_sync(describe(last, now))
            last = snapshot()

class NoCache(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')    # a normal refresh always shows the latest
        super().end_headers()
    def log_message(self, *args):
        pass                                             # keep the window readable

def local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('10.255.255.255', 1))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except OSError:
        return None

def main():
    run_sync('starting up')
    threading.Thread(target=watch, daemon=True).start()
    handler = functools.partial(NoCache, directory=SITE)
    socketserver.ThreadingTCPServer.allow_reuse_address = True
    with socketserver.ThreadingTCPServer(('', PORT), handler) as httpd:
        ip = local_ip()
        print('NXS site is running.')
        print(f'  On this computer:   http://localhost:{PORT}')
        if ip:
            print(f'  On phones (Wi-Fi):  http://{ip}:{PORT}')
        print('Watching the spreadsheet and the image folders. Keep this window open.\n')
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print('Stopped.')

if __name__ == '__main__':
    main()
