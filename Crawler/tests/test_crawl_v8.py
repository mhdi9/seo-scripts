"""Offline process-level regression tests; no real website is crawled."""
from contextlib import closing
import importlib.util
import os
from pathlib import Path
import signal
import sqlite3
import subprocess
import sys
import tempfile
import time
import unittest
from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / 'crawl-v8.py'
if not SCRIPT.exists():
    SCRIPT = Path(__file__).with_name('crawl-v8.py')


def worker(script, mode, output):
    spec = importlib.util.spec_from_file_location('crawler', script)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    m.MIN_DELAY_SECONDS = m.MAX_DELAY_SECONDS = 60 if mode in ('stop', 'browser-stop') else 0
    m.LONG_PAUSE_EVERY_MIN = m.LONG_PAUSE_EVERY_MAX = 9999
    m.next_long_pause_after = 9999
    m.COLLECT_INTERNAL_LINKS = mode == 'links'
    m.detect_cookie_challenge = lambda url: (mode.startswith('browser'), 'offline fixture')
    def fetch(*args):
        url = args[-1]
        n = int(url.rstrip('/').split('/')[-1])
        return dict(first_status=200, final_status=200, content_type='text/html', retry_after='',
                    html=f'<title>Page {n}</title><meta name="description" content="description">'
                         f'<main><h1>Heading</h1><a href="/{n+1 if n<3 else 3}">Next {n}</a></main>')
    m.fetch_page_requests = m.fetch_page = fetch
    class Browser:
        def new_context(self): return self
        def new_page(self): return self
        def close(self): pass
    class Manager:
        def __enter__(self):
            self.chromium = self
            return self
        def launch(self, **kw): return Browser()
        def __exit__(self, *args): pass
    m.sync_playwright = Manager
    if mode == 'fail-export':
        def fail(*args, **kw): raise OSError('simulated disk failure')
        m.pd.ExcelWriter = fail
    if mode == 'fail-replace':
        def fail(*args): raise OSError('simulated replacement failure')
        m.os.replace = fail
    m.crawl_website('https://fixture.test/1', output_path=Path(output))


class CrawlV8Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.output = Path(self.tmp.name) / 'result.xlsx'
    def tearDown(self): self.tmp.cleanup()
    def launch(self, mode):
        return subprocess.Popen([sys.executable, __file__, '--worker', str(SCRIPT), mode, str(self.output)],
                                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    def rows(self, sheet='crawl data'):
        w = load_workbook(self.output, read_only=True)
        try: return list(w[sheet].values)
        finally: w.close()
    def wait_page(self, p):
        db = Path(str(self.output)+'.checkpoint.sqlite3')
        deadline = time.monotonic()+15
        while time.monotonic()<deadline:
            if p.poll() is not None: self.fail(str(p.communicate()))
            try:
                with closing(sqlite3.connect(f'{db.as_uri()}?mode=ro', uri=True)) as c:
                    if c.execute('SELECT count(*) FROM crawl_rows').fetchone()[0] >= 1: return db
            except sqlite3.Error: pass
            time.sleep(.05)
        p.kill(); p.communicate(); self.fail('checkpoint timeout')
    def test_normal(self):
        p=self.launch('normal'); out,err=p.communicate(timeout=15)
        self.assertEqual(p.returncode,0,err); self.assertEqual(len(self.rows()),4)
        self.assertIn('Output saved to',out)
    def test_browser(self):
        p=self.launch('browser'); out,err=p.communicate(timeout=15)
        self.assertEqual(p.returncode,0,err); self.assertEqual(len(self.rows()),4)
    def test_internal_links(self):
        p=self.launch('links'); out,err=p.communicate(timeout=15)
        self.assertEqual(p.returncode,0,err); self.assertEqual(len(self.rows('internal links')),4)
    def test_sigint(self): self.check_signal(signal.SIGINT, 'stop')
    def test_sigterm(self): self.check_signal(signal.SIGTERM, 'stop')
    def test_browser_sigterm(self): self.check_signal(signal.SIGTERM,'browser-stop')
    def check_signal(self,sig,mode):
        p=self.launch(mode)
        try:
            self.wait_page(p); p.send_signal(sig); out,err=p.communicate(timeout=10)
            self.assertEqual(p.returncode,0,err); self.assertEqual(len(self.rows()),2)
            self.assertIn('stopped by request',out)
        finally:
            if p.poll() is None: p.kill(); p.communicate()
    def test_sigkill_recovery(self):
        p=self.launch('stop')
        try:
            db=self.wait_page(p); p.kill(); p.communicate(timeout=5)
            self.assertFalse(self.output.exists())
            result=subprocess.run([sys.executable,str(SCRIPT),'--recover',str(db)],capture_output=True,text=True,timeout=15)
            self.assertEqual(result.returncode,0,result.stderr); self.assertEqual(len(self.rows()),2)
        finally:
            if p.poll() is None: p.kill(); p.communicate()
    def test_export_failure_preserves_workbook_and_checkpoint(self):
        self.output.write_bytes(b'previous report')
        p=self.launch('fail-export'); out,err=p.communicate(timeout=15)
        self.assertNotEqual(p.returncode,0)
        self.assertEqual(self.output.read_bytes(),b'previous report')
        self.assertIn('Recovery checkpoint',err)
        result=subprocess.run([sys.executable,str(SCRIPT),'--recover',str(self.output)+'.checkpoint.sqlite3'],capture_output=True,text=True,timeout=15)
        self.assertEqual(result.returncode,0,result.stderr); self.assertEqual(len(self.rows()),4)
    def test_atomic_replacement_failure(self):
        self.output.write_bytes(b'previous report')
        p=self.launch('fail-replace'); out,err=p.communicate(timeout=15)
        self.assertNotEqual(p.returncode,0)
        self.assertEqual(self.output.read_bytes(),b'previous report')
        self.assertEqual(list(self.output.parent.glob('.crawl-*.xlsx')),[])
    def test_existing_checkpoint_is_not_overwritten(self):
        p=self.launch('normal'); p.communicate(timeout=15)
        db=Path(str(self.output)+'.checkpoint.sqlite3'); before=db.read_bytes()
        p=self.launch('normal'); out,err=p.communicate(timeout=15)
        self.assertNotEqual(p.returncode,0); self.assertEqual(before,db.read_bytes())

if __name__ == '__main__':
    if len(sys.argv)>1 and sys.argv[1]=='--worker': worker(*sys.argv[2:])
    else: unittest.main()
