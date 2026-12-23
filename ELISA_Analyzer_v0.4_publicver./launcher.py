"""Local desktop entry point; analysis and Excel logic remain in server.py."""
import sys
import threading
import webbrowser
from urllib.request import urlopen, Request
import json
from http.server import ThreadingHTTPServer
from server import Handler

class LocalHandler(Handler):
    def log_message(self, *args):
        pass
    def _trusted(self):
        host = f'127.0.0.1:{self.server.server_port}'
        return self.headers.get('Host') == host and self.headers.get('Origin') in (None, 'http://' + host)
    def do_GET(self):
        if not self._trusted():
            self.send(b'Forbidden', 'text/plain', 403)
            return
        super().do_GET()
    def do_POST(self):
        if not self._trusted() or self.headers.get_content_type() != 'application/json':
            self.send(b'Forbidden', 'text/plain', 403)
            return
        super().do_POST()

def start_server():
    server = ThreadingHTTPServer(('127.0.0.1', 0), LocalHandler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server, f'http://127.0.0.1:{server.server_port}'

def stop_server(server):
    server.shutdown()
    server.server_close()

def self_test():
    server, url = start_server()
    try:
        with urlopen(url, timeout=10) as response:
            assert b'ELISA Analyzer' in response.read()
        rows = [dict(plate='Demo', well=w, wavelength='450', mouse_id=m, toxin='YH', reagent='Fab', sample_id=s, sample_type=t, od=o, control_scope='Demo') for w,m,s,t,o in [('A1','','培养基','medium','.05'),('A2','','培养基','medium','.05'),('B1','M2','synthetic-1','cell','.12'),('B2','M2','synthetic-2','cell','.10')]]
        payload = dict(rows=rows, observation=90, mouse_controls=True)
        with urlopen(Request(url+'/analyze', data=json.dumps(payload).encode(), headers={'Content-Type':'application/json'}), timeout=10) as response:
            result = json.load(response)
        assert [x['status'] for x in result['wells'] if x['well'] in ('B1','B2')] == ['阳性','观察']
    finally:
        stop_server(server)

def main():
    if '--self-test' in sys.argv:
        self_test()
        return
    import tkinter as tk
    from tkinter import messagebox
    root = tk.Tk()
    root.title('ELISA Analyzer V0.4')
    root.geometry('390x205')
    root.resizable(False, False)
    try:
        server, url = start_server()
    except Exception as exc:
        messagebox.showerror('ELISA Analyzer', str(exc), parent=root)
        root.destroy()
        return
    def open_page():
        if not webbrowser.open(url):
            messagebox.showinfo('打开浏览器', '请在浏览器输入：'+url, parent=root)
    def close():
        if messagebox.askyesno('退出', '请先导出未保存的结果。确认退出？', parent=root):
            root.destroy()
    root.protocol('WM_DELETE_WINDOW', close)
    tk.Label(root, text='ELISA Analyzer V0.4', font=('Arial', 17, 'bold')).pack(pady=(18,5))
    tk.Label(root, text='本地运行 · 无需联网').pack()
    entry = tk.Entry(root, justify='center', width=35)
    entry.insert(0, url); entry.config(state='readonly'); entry.pack(pady=8)
    tk.Button(root, text='打开分析工具', command=open_page, width=24).pack(pady=3)
    tk.Button(root, text='退出程序', command=close, width=24).pack(pady=3)
    root.after(250, open_page)
    try:
        root.mainloop()
    finally:
        stop_server(server)

if __name__ == '__main__':
    main()
