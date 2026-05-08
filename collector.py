"""
减减采集器 v2.2 - 网页文字与链接采集工具
只采集网页所有文字和对应超链接及当前网址
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import json
import csv
import os
import time
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side


HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
                  '(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
}

EXCEL_CELL_MAX = 32000


def safe_str(val, max_len=None):
    if val is None:
        return ''
    s = str(val)
    if max_len and len(s) > max_len:
        s = s[:max_len]
    return s


class CollectorApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("减减采集器 v2.2")
        self.root.geometry("850x700")
        self.root.resizable(True, True)
        self.root.minsize(700, 550)

        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icon.ico')
        if os.path.exists(icon_path):
            try:
                self.root.iconbitmap(icon_path)
            except Exception:
                pass

        self.running = False
        self.stop_event = threading.Event()
        self.collected_data = []
        self.session = requests.Session()
        self.session.headers.update(HEADERS)

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill='both', expand=True)

        # ===== ROW 1: URL Input =====
        url_frame = ttk.LabelFrame(main, text="网址输入 (每行一个网址，支持批量)", padding=6)
        url_frame.pack(fill='x', pady=(0, 4))

        self.url_text = tk.Text(url_frame, height=3, font=('微软雅黑', 9), wrap='none')
        url_sy = ttk.Scrollbar(url_frame, orient='vertical', command=self.url_text.yview)
        self.url_text.configure(yscrollcommand=url_sy.set)
        self.url_text.pack(side='left', fill='both', expand=True)
        url_sy.pack(side='right', fill='y')

        # ===== ROW 2: Control Buttons =====
        ctrl_frame = ttk.Frame(main)
        ctrl_frame.pack(fill='x', pady=(0, 4))

        ttk.Button(ctrl_frame, text="导入网址文件", command=self.import_urls).pack(side='left', padx=2)
        ttk.Button(ctrl_frame, text="清空网址", command=self.clear_urls).pack(side='left', padx=2)

        ttk.Separator(ctrl_frame, orient='vertical').pack(side='left', fill='y', padx=6)

        self.fetch_btn = ttk.Button(ctrl_frame, text="[ 开始采集 ]", command=self.start_collect)
        self.fetch_btn.pack(side='left', padx=4)

        self.stop_btn = ttk.Button(ctrl_frame, text="[ 停止 ]", command=self.stop_collect, state='disabled')
        self.stop_btn.pack(side='left', padx=2)

        self.url_count_var = tk.StringVar(value='共 0 个网址')
        ttk.Label(ctrl_frame, textvariable=self.url_count_var).pack(side='left', padx=10)

        # ===== ROW 3: Status + Progress =====
        status_frame = ttk.Frame(main)
        status_frame.pack(fill='x', pady=(0, 2))
        self.status_var = tk.StringVar(value='就绪')
        ttk.Label(status_frame, textvariable=self.status_var).pack(side='left')
        self.progress_var = tk.StringVar(value='')
        ttk.Label(status_frame, textvariable=self.progress_var).pack(side='right')

        self.progress_bar = ttk.Progressbar(main, mode='determinate')
        self.progress_bar.pack(fill='x', pady=(0, 4))

        # ===== ROW 4: EXPORT BUTTONS (placed BEFORE preview) =====
        export_frame = ttk.LabelFrame(main, text=">>> 导出数据 <<<", padding=6)
        export_frame.pack(fill='x', pady=(0, 4))

        btn_inner = ttk.Frame(export_frame)
        btn_inner.pack(fill='x')

        ttk.Button(btn_inner, text="导出 Excel (.xlsx)", command=self.export_excel).pack(side='left', padx=4, ipadx=8)
        ttk.Button(btn_inner, text="导出 CSV", command=self.export_csv).pack(side='left', padx=4, ipadx=8)
        ttk.Button(btn_inner, text="导出 TXT", command=self.export_txt).pack(side='left', padx=4, ipadx=8)
        ttk.Button(btn_inner, text="导出 JSON", command=self.export_json).pack(side='left', padx=4, ipadx=8)
        ttk.Button(btn_inner, text="清空结果", command=self.clear_data).pack(side='right', padx=4)

        self.export_msg_var = tk.StringVar(value='')
        ttk.Label(export_frame, textvariable=self.export_msg_var, foreground='#666').pack(fill='x', pady=(2, 0))

        # ===== ROW 5: Data Preview (Notebook - takes remaining space) =====
        preview_frame = ttk.LabelFrame(main, text="采集结果预览", padding=4)
        preview_frame.pack(fill='both', expand=True, pady=(0, 0))

        self.notebook = ttk.Notebook(preview_frame)
        self.notebook.pack(fill='both', expand=True)

        # Tab 1: Links
        links_tab = ttk.Frame(self.notebook)
        self.notebook.add(links_tab, text='超链接列表')

        link_cols = ('seq', 'src_url', 'src_title', 'link_text', 'link_href')
        self.tree = ttk.Treeview(links_tab, columns=link_cols, show='headings', height=10)
        self.tree.heading('seq', text='#')
        self.tree.heading('src_url', text='来源网址')
        self.tree.heading('src_title', text='来源网址标题')
        self.tree.heading('link_text', text='链接文字')
        self.tree.heading('link_href', text='链接地址')
        self.tree.column('seq', width=35, anchor='center')
        self.tree.column('src_url', width=200)
        self.tree.column('src_title', width=130)
        self.tree.column('link_text', width=200)
        self.tree.column('link_href', width=280)

        tree_sy = ttk.Scrollbar(links_tab, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_sy.set)
        self.tree.pack(side='left', fill='both', expand=True)
        tree_sy.pack(side='right', fill='y')

        # Tab 2: Text
        text_tab = ttk.Frame(self.notebook)
        self.notebook.add(text_tab, text='文字内容')
        self.text_box = tk.Text(text_tab, wrap='word', font=('微软雅黑', 9), state='disabled')
        text_sy = ttk.Scrollbar(text_tab, orient='vertical', command=self.text_box.yview)
        self.text_box.configure(yscrollcommand=text_sy.set)
        self.text_box.pack(side='left', fill='both', expand=True)
        text_sy.pack(side='right', fill='y')

        # Tab 3: Summary
        summ_tab = ttk.Frame(self.notebook)
        self.notebook.add(summ_tab, text='采集汇总')
        self.summ_box = tk.Text(summ_tab, wrap='word', font=('微软雅黑', 9), state='disabled')
        summ_sy = ttk.Scrollbar(summ_tab, orient='vertical', command=self.summ_box.yview)
        self.summ_box.configure(yscrollcommand=summ_sy.set)
        self.summ_box.pack(side='left', fill='both', expand=True)
        summ_sy.pack(side='right', fill='y')

    # ===== URL Management =====

    def _get_urls(self):
        raw = self.url_text.get('1.0', 'end').strip()
        if not raw:
            return []
        urls = []
        for line in raw.split('\n'):
            line = line.strip()
            if not line:
                continue
            if not line.startswith(('http://', 'https://')):
                line = 'https://' + line
            urls.append(line)
        return urls

    def import_urls(self):
        path = filedialog.askopenfilename(
            title="选择网址文件",
            filetypes=[('文本文件', '*.txt'), ('CSV', '*.csv'), ('所有文件', '*.*')]
        )
        if not path:
            return
        try:
            with open(path, 'r', encoding='utf-8') as f:
                content = f.read()
            lines = []
            for line in content.strip().split('\n'):
                line = line.strip()
                if line:
                    lines.append(line.split(',')[0].strip().strip('"'))
            self.url_text.insert('end', '\n'.join(lines) + '\n')
            self._update_count()
            messagebox.showinfo("成功", f"已导入 {len(lines)} 个网址")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    def clear_urls(self):
        self.url_text.delete('1.0', 'end')
        self._update_count()

    def _update_count(self):
        self.url_count_var.set(f'共 {len(self._get_urls())} 个网址')

    # ===== Collection =====

    def start_collect(self):
        if self.running:
            return
        urls = self._get_urls()
        if not urls:
            messagebox.showwarning("提示", "请输入至少一个网址")
            return
        self.running = True
        self.stop_event.clear()
        self.fetch_btn.config(state='disabled')
        self.stop_btn.config(state='normal')
        self.progress_bar['value'] = 0
        self.progress_bar['maximum'] = len(urls)
        threading.Thread(target=self._batch_worker, args=(urls,), daemon=True).start()

    def stop_collect(self):
        self.stop_event.set()

    def _batch_worker(self, urls):
        total = len(urls)
        ok = 0
        fail = 0
        for idx, url in enumerate(urls):
            if self.stop_event.is_set():
                self.root.after(0, lambda: self.status_var.set(f'已停止'))
                break
            self.root.after(0, lambda i=idx, u=url: (
                self.status_var.set(f'[{i+1}/{total}] {u[:60]}'),
                self.progress_bar.configure(value=i)
            ))
            try:
                self._collect_one(url)
                ok += 1
            except Exception as e:
                fail += 1
            if idx < total - 1 and not self.stop_event.is_set():
                time.sleep(0.5)
        self.root.after(0, lambda: self.progress_bar.configure(value=total))
        self.root.after(0, lambda: self.status_var.set(f'完成: 成功{ok} 失败{fail} 共{total}'))
        self.root.after(0, self._refresh_views)
        self.root.after(0, self._finish)

    def _collect_one(self, url):
        resp = self.session.get(url, timeout=15, allow_redirects=True)
        resp.raise_for_status()
        resp.encoding = resp.apparent_encoding or 'utf-8'

        soup = BeautifulSoup(resp.text, 'lxml')
        for t in soup.find_all(['script', 'style', 'noscript', 'iframe', 'svg']):
            t.decompose()

        title = soup.title.string.strip() if soup.title and soup.title.string else '(无标题)'
        body = soup.find('body')
        text = body.get_text('\n', strip=True) if body else soup.get_text('\n', strip=True)
        clean = '\n'.join(l.strip() for l in text.split('\n') if l.strip())

        links = []
        seen = set()
        for a in soup.find_all('a', href=True):
            href = a['href'].strip()
            if href.startswith(('javascript:', 'mailto:', 'tel:', '#')):
                continue
            full = urljoin(resp.url, href)
            txt = a.get_text(strip=True) or href
            if full not in seen:
                seen.add(full)
                links.append({'text': txt, 'href': full})

        result = {
            'url': resp.url, 'title': title, 'text': clean,
            'links': links, 'text_length': len(clean), 'link_count': len(links),
        }
        self.collected_data.append(result)
        self.root.after(0, lambda r=result: self._add_links_to_tree(r))

    def _add_links_to_tree(self, r):
        for link in r['links']:
            self.tree.insert('', 'end', values=(
                len(self.tree.get_children()) + 1,
                safe_str(r['url'], 80),
                safe_str(r['title'], 50),
                safe_str(link['text'], 80),
                safe_str(link['href']),
            ))

    def _refresh_views(self):
        # Text tab
        self.text_box.config(state='normal')
        self.text_box.delete('1.0', 'end')
        for d in self.collected_data:
            self.text_box.insert('end', f"{'='*50}\n网址: {d['url']}\n标题: {d['title']}\n{'='*50}\n\n")
            self.text_box.insert('end', d['text'] + '\n\n')
        self.text_box.config(state='disabled')
        # Summary tab
        self.summ_box.config(state='normal')
        self.summ_box.delete('1.0', 'end')
        tt = sum(d['text_length'] for d in self.collected_data)
        tl = sum(d['link_count'] for d in self.collected_data)
        s = f"采集汇总\n{'='*40}\n\n页面数: {len(self.collected_data)}\n总文字: {tt:,} 字\n总链接: {tl:,} 个\n\n"
        for i, d in enumerate(self.collected_data, 1):
            s += f"{i}. {d['title'][:40]}  |  文字{d['text_length']:,}  链接{d['link_count']}\n   {d['url']}\n\n"
        self.summ_box.insert('1.0', s)
        self.summ_box.config(state='disabled')

    def _finish(self):
        self.running = False
        self.fetch_btn.config(state='normal')
        self.stop_btn.config(state='disabled')

    def clear_data(self):
        self.collected_data.clear()
        for i in self.tree.get_children():
            self.tree.delete(i)
        for w in [self.text_box, self.summ_box]:
            w.config(state='normal')
            w.delete('1.0', 'end')
            w.config(state='disabled')
        self.status_var.set('已清空')
        self.progress_bar['value'] = 0

    # ===== EXPORTS =====

    def export_excel(self):
        if not self.collected_data:
            messagebox.showinfo("提示", "没有数据可导出")
            return
        path = filedialog.asksaveasfilename(
            defaultextension='.xlsx',
            filetypes=[('Excel', '*.xlsx')],
            initialfile='采集结果.xlsx'
        )
        if not path:
            return
        try:
            hf = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
            hp = PatternFill(start_color='2980B9', end_color='2980B9', fill_type='solid')
            ha = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cf = Font(name='微软雅黑', size=10)
            ca = Alignment(vertical='top', wrap_text=True)
            bd = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))

            def set_cell(ws, r, c, v):
                cell = ws.cell(row=r, column=c, value=safe_str(v, EXCEL_CELL_MAX))
                cell.font = cf
                cell.alignment = ca
                cell.border = bd
                return cell

            def set_hdr(ws, headers, r=1):
                for c, h in enumerate(headers, 1):
                    cell = ws.cell(row=r, column=c, value=h)
                    cell.font = hf
                    cell.fill = hp
                    cell.alignment = ha
                    cell.border = bd

            wb = Workbook()

            # Sheet 1: Links
            ws1 = wb.active
            ws1.title = '超链接'
            set_hdr(ws1, ['序号', '来源网址', '来源网址标题', '链接文字', '链接地址'])
            row = 2
            for data in self.collected_data:
                if not data['links']:
                    set_cell(ws1, row, 1, '-')
                    set_cell(ws1, row, 2, data['url'])
                    set_cell(ws1, row, 3, data['title'])
                    set_cell(ws1, row, 4, '(无链接)')
                    set_cell(ws1, row, 5, '-')
                    row += 1
                else:
                    for i, lnk in enumerate(data['links'], 1):
                        set_cell(ws1, row, 1, i)
                        set_cell(ws1, row, 2, data['url'])
                        set_cell(ws1, row, 3, data['title'])
                        set_cell(ws1, row, 4, lnk['text'])
                        set_cell(ws1, row, 5, lnk['href'])
                        row += 1
            ws1.column_dimensions['A'].width = 6
            ws1.column_dimensions['B'].width = 40
            ws1.column_dimensions['C'].width = 25
            ws1.column_dimensions['D'].width = 35
            ws1.column_dimensions['E'].width = 55
            if row > 2:
                ws1.auto_filter.ref = f"A1:E{row - 1}"

            # Sheet 2: Text
            ws2 = wb.create_sheet('文字内容')
            set_hdr(ws2, ['序号', '来源网址', '来源网址标题', '文字内容', '文字长度'])
            for i, d in enumerate(self.collected_data, 1):
                set_cell(ws2, i + 1, 1, i)
                set_cell(ws2, i + 1, 2, d['url'])
                set_cell(ws2, i + 1, 3, d['title'])
                set_cell(ws2, i + 1, 4, d['text'])
                set_cell(ws2, i + 1, 5, d['text_length'])
            ws2.column_dimensions['A'].width = 6
            ws2.column_dimensions['B'].width = 40
            ws2.column_dimensions['C'].width = 25
            ws2.column_dimensions['D'].width = 80
            ws2.column_dimensions['E'].width = 10

            # Sheet 3: Summary
            ws3 = wb.create_sheet('采集汇总')
            tt = sum(d['text_length'] for d in self.collected_data)
            tl = sum(d['link_count'] for d in self.collected_data)
            rows = [
                ['减减采集器 - 采集汇总'], [''],
                ['采集页面数', len(self.collected_data)],
                ['总文字量', tt], ['总链接数', tl], [''],
                ['序号', '页面标题', '来源网址', '文字量', '链接数'],
            ]
            for r in rows:
                ws3.append(r)
            for i, d in enumerate(self.collected_data, 1):
                ws3.append([i, d['title'], d['url'], d['text_length'], d['link_count']])
            ws3.cell(row=1, column=1).font = Font(name='微软雅黑', bold=True, size=14)
            for c in range(1, 6):
                ws3.cell(row=7, column=c).font = Font(name='微软雅黑', bold=True, size=11)
            ws3.column_dimensions['A'].width = 8
            ws3.column_dimensions['B'].width = 40
            ws3.column_dimensions['C'].width = 50
            ws3.column_dimensions['D'].width = 10
            ws3.column_dimensions['E'].width = 10

            wb.save(path)
            wb.close()
            total_links = sum(d['link_count'] for d in self.collected_data)
            self.export_msg_var.set(f'已导出: {os.path.basename(path)} ({len(self.collected_data)}页面, {total_links}链接)')
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except PermissionError:
            messagebox.showerror("失败", "文件被占用，请关闭已打开的Excel后重试")
        except Exception as e:
            messagebox.showerror("失败", f"导出出错:\n{type(e).__name__}: {e}")

    def export_csv(self):
        if not self.collected_data:
            messagebox.showinfo("提示", "没有数据可导出")
            return
        path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[('CSV', '*.csv')], initialfile='采集结果.csv')
        if not path:
            return
        try:
            with open(path, 'w', newline='', encoding='utf-8-sig') as f:
                w = csv.writer(f)
                w.writerow(['序号', '来源网址', '来源网址标题', '链接文字', '链接地址'])
                n = 0
                for d in self.collected_data:
                    for lnk in d['links']:
                        n += 1
                        w.writerow([n, d['url'], d['title'], lnk['text'], lnk['href']])
            self.export_msg_var.set(f'已导出: {os.path.basename(path)}')
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    def export_txt(self):
        if not self.collected_data:
            messagebox.showinfo("提示", "没有数据可导出")
            return
        path = filedialog.asksaveasfilename(defaultextension='.txt', filetypes=[('TXT', '*.txt')], initialfile='采集结果.txt')
        if not path:
            return
        try:
            with open(path, 'w', encoding='utf-8') as f:
                for d in self.collected_data:
                    f.write(f"{'='*60}\n网址: {d['url']}\n标题: {d['title']}\n{'='*60}\n\n")
                    f.write(d['text'] + f"\n\n--- 超链接 ({d['link_count']}个) ---\n")
                    for i, lnk in enumerate(d['links'], 1):
                        f.write(f"  {i}. [{lnk['text']}] -> {lnk['href']}\n")
                    f.write('\n')
            self.export_msg_var.set(f'已导出: {os.path.basename(path)}')
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    def export_json(self):
        if not self.collected_data:
            messagebox.showinfo("提示", "没有数据可导出")
            return
        path = filedialog.asksaveasfilename(defaultextension='.json', filetypes=[('JSON', '*.json')], initialfile='采集结果.json')
        if not path:
            return
        try:
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(self.collected_data, f, ensure_ascii=False, indent=2)
            self.export_msg_var.set(f'已导出: {os.path.basename(path)}')
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    def _on_close(self):
        self.stop_event.set()
        self.session.close()
        self.root.destroy()

    def run(self):
        self.root.mainloop()


if __name__ == '__main__':
    app = CollectorApp()
    app.run()
