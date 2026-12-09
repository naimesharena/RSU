#!/usr/bin/env python3
"""Small local desktop GUI for generating one client's tax workpaper."""
from pathlib import Path
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

HERE = Path(__file__).resolve().parent
GENERATOR = HERE / 'build_tax_working.py'

class WorkpaperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title('India Tax Workpaper Builder')
        self.root.geometry('760x610')
        self.root.minsize(660, 540)
        self.messages = queue.Queue()
        self.result_path = None

        outer = ttk.Frame(root, padding=20)
        outer.pack(fill='both', expand=True)
        ttk.Label(outer, text='India Tax Workpaper Builder', font=('TkDefaultFont', 18, 'bold')).pack(anchor='w')
        ttk.Label(outer, text='Runs locally. Select one client’s supported PDFs and Excel exports; source files are not uploaded.', wraplength=700).pack(anchor='w', pady=(4, 16))

        form = ttk.Frame(outer)
        form.pack(fill='x')
        self.input_dir = tk.StringVar()
        self.output_file = tk.StringVar()
        self.client_label = tk.StringVar(value='Client')
        self.fy_start = tk.StringVar(value='2025')
        self.fa_year = tk.StringVar(value='2025')
        self._path_row(form, 0, 'Client input folder', self.input_dir, self.choose_input)
        self._path_row(form, 1, 'Output workbook', self.output_file, self.choose_output)
        ttk.Label(form, text='Neutral client label').grid(row=2, column=0, sticky='w', pady=7)
        ttk.Entry(form, textvariable=self.client_label).grid(row=2, column=1, sticky='ew', padx=(10, 10), pady=7)
        ttk.Label(form, text='Financial-year start').grid(row=3, column=0, sticky='w', pady=7)
        ttk.Entry(form, textvariable=self.fy_start, width=12).grid(row=3, column=1, sticky='w', padx=(10, 0), pady=7)
        ttk.Label(form, text='FA calendar year').grid(row=4, column=0, sticky='w', pady=7)
        ttk.Entry(form, textvariable=self.fa_year, width=12).grid(row=4, column=1, sticky='w', padx=(10, 0), pady=7)
        form.columnconfigure(1, weight=1)

        ttk.Label(outer, text='Supported inputs: one calculation workbook (FA VALUATION, G&L, dividend, exchangerate), G&L_Expanded files, ByStatus Sellable workbooks, and E*TRADE cash-activity PDFs.', wraplength=700).pack(anchor='w', pady=(12, 8))
        ttk.Label(outer, text='Use a separate input folder and output workbook for each person. Avoid PANs or sensitive identifiers in the label. This creates a review workbook, not a filed tax return.', wraplength=700, foreground='#8a4b08').pack(anchor='w', pady=(0, 14))

        buttons = ttk.Frame(outer)
        buttons.pack(fill='x', pady=(0, 10))
        self.generate_button = ttk.Button(buttons, text='Generate workpaper', command=self.generate)
        self.generate_button.pack(side='left')
        self.open_button = ttk.Button(buttons, text='Open output folder', command=self.open_output_folder, state='disabled')
        self.open_button.pack(side='left', padx=8)
        self.status = tk.StringVar(value='Ready')
        ttk.Label(buttons, textvariable=self.status).pack(side='right')

        log_frame = ttk.LabelFrame(outer, text='Progress and review messages', padding=8)
        log_frame.pack(fill='both', expand=True)
        self.log = tk.Text(log_frame, height=14, wrap='word', state='disabled')
        scroll = ttk.Scrollbar(log_frame, orient='vertical', command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        self._write('Choose one client folder and an output path, then select Generate workpaper.')
        self.root.after(100, self.poll_messages)

    def _path_row(self, parent, row, label, variable, command):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky='w', pady=7)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky='ew', padx=(10, 8), pady=7)
        ttk.Button(parent, text='Browse…', command=command).grid(row=row, column=2, pady=7)

    def choose_input(self):
        path = filedialog.askdirectory(title='Choose one client’s source-file folder')
        if path:
            self.input_dir.set(path)
            if not self.output_file.get():
                self.output_file.set(str(Path(path) / 'income_tax_return_working.xlsx'))

    def choose_output(self):
        initial = self.input_dir.get() or str(Path.home())
        path = filedialog.asksaveasfilename(title='Save client workpaper', initialdir=initial,
              initialfile='income_tax_return_working.xlsx', defaultextension='.xlsx',
              filetypes=[('Excel workbook','*.xlsx')])
        if path:
            self.output_file.set(path)

    def _write(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text.rstrip() + '\n')
        self.log.see('end')
        self.log.configure(state='disabled')

    def generate(self):
        folder = Path(self.input_dir.get()).expanduser()
        output = Path(self.output_file.get()).expanduser()
        label = self.client_label.get().strip() or 'Client'
        try:
            fy = int(self.fy_start.get().strip())
            fa_year = int(self.fa_year.get().strip())
            if not 1900 <= fy <= 2200 or not 1900 <= fa_year <= 2200:
                raise ValueError
        except ValueError:
            messagebox.showerror('Check years', 'Enter four-digit years for both periods.')
            return
        if not folder.is_dir():
            messagebox.showerror('Choose input folder', 'Select an existing folder containing this client’s source files.')
            return
        if output.suffix.lower() != '.xlsx':
            messagebox.showerror('Choose output file', 'The output filename must end in .xlsx.')
            return
        if output.exists() and not messagebox.askyesno('Replace file?', f'{output.name} already exists. Replace it?'):
            return
        command = [sys.executable, str(GENERATOR), '--input-dir', str(folder.resolve()), '--output', str(output.resolve()),
                   '--client-label', label, '--financial-year-start', str(fy), '--fa-calendar-year', str(fa_year)]
        self.generate_button.configure(state='disabled')
        self.open_button.configure(state='disabled')
        self.status.set('Working…')
        self._write(f'Running for label “{label}” with input folder: {folder}')
        threading.Thread(target=self._run, args=(command, output.resolve()), daemon=True).start()

    def _run(self, command, output):
        try:
            process = subprocess.Popen(command, cwd=HERE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                       text=True, encoding='utf-8', errors='replace')
            for line in process.stdout:
                self.messages.put(('log', line.rstrip()))
            code = process.wait()
            self.messages.put(('done', (code, output)))
        except Exception as exc:
            self.messages.put(('failed', str(exc)))

    def poll_messages(self):
        try:
            while True:
                kind, value = self.messages.get_nowait()
                if kind == 'log': self._write(value)
                elif kind == 'done':
                    code, output = value
                    self.generate_button.configure(state='normal')
                    if code == 0 and output.exists():
                        self.result_path = output
                        self.status.set('Finished — review Exceptions and Formula audit')
                        self.open_button.configure(state='normal')
                        self._write(f'Created: {output}')
                        messagebox.showinfo('Workpaper generated', f'Created workbook:\n{output}\n\nReview the Exceptions and Formula audit tabs before using any figures.')
                    else:
                        self.status.set('Generation failed')
                        self._write('Generation failed. Check the messages above and confirm the supported source files are present.')
                        messagebox.showerror('Could not generate', 'The generator returned an error. Review the progress messages and verify the source file layouts.')
                elif kind == 'failed':
                    self.generate_button.configure(state='normal')
                    self.status.set('Generation failed')
                    self._write(value)
                    messagebox.showerror('Could not start generator', value)
        except queue.Empty:
            pass
        self.root.after(100, self.poll_messages)

    def open_output_folder(self):
        if not self.result_path: return
        folder = self.result_path.parent
        try:
            if sys.platform.startswith('win'): os.startfile(folder)
            elif sys.platform == 'darwin': subprocess.Popen(['open', str(folder)])
            else: subprocess.Popen(['xdg-open', str(folder)])
        except Exception as exc:
            messagebox.showerror('Could not open folder', str(exc))

if __name__ == '__main__':
    root = tk.Tk()
    WorkpaperGUI(root)
    root.mainloop()
