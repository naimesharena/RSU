#!/usr/bin/env python3
"""Local desktop GUI: select source files (not a folder) and build one client's workpaper."""
from pathlib import Path
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
GENERATOR = HERE / 'build_tax_working.py'

class WorkpaperGUI:
    def __init__(self, root):
        self.root = root
        self.root.title('India Tax Workpaper Builder')
        self.root.geometry('850x770')
        self.root.minsize(720, 680)
        self.messages = queue.Queue()
        self.result_path = None
        self.temp_workspace = None
        self.file_lists = {}

        outer = ttk.Frame(root, padding=18)
        outer.pack(fill='both', expand=True)
        ttk.Label(outer, text='India Tax Workpaper Builder', font=('TkDefaultFont', 18, 'bold')).pack(anchor='w')
        ttk.Label(outer, text='Select source files for one client. Processing is local; source documents are not uploaded.', wraplength=800).pack(anchor='w', pady=(4, 12))

        self.calc_file = tk.StringVar()
        self.fx_file = tk.StringVar()
        self.fx_sheet = tk.StringVar(value='Auto detect')
        calc_row = ttk.Frame(outer)
        calc_row.pack(fill='x', pady=4)
        ttk.Label(calc_row, text='Calculation workbook (required)', width=32).pack(side='left', anchor='w')
        ttk.Entry(calc_row, textvariable=self.calc_file).pack(side='left', fill='x', expand=True, padx=8)
        ttk.Button(calc_row, text='Select file…', command=self.choose_calculation).pack(side='right')

        fx_row = ttk.Frame(outer)
        fx_row.pack(fill='x', pady=4)
        ttk.Label(fx_row, text='Optional INR/rate workbook', width=32).pack(side='left')
        ttk.Entry(fx_row, textvariable=self.fx_file).pack(side='left', fill='x', expand=True, padx=8)
        ttk.Button(fx_row, text='Select file…', command=self.choose_fx).pack(side='right')

        ttk.Label(outer, text='Select stock price sheets (multi-select); leave empty to auto-detect. FX sheet selection applies to the INR workbook, or the calculation workbook if none is selected.').pack(anchor='w', pady=(5, 2))
        self.price_sheet_list = tk.Listbox(outer, height=3, selectmode='extended', exportselection=False)
        self.price_sheet_list.pack(fill='x', pady=(0, 3))
        fx_sheet_row=ttk.Frame(outer); fx_sheet_row.pack(fill='x', pady=(0, 4))
        ttk.Label(fx_sheet_row,text='Exchange-rate sheet').pack(side='left')
        self.fx_sheet_combo=ttk.Combobox(fx_sheet_row,textvariable=self.fx_sheet,state='readonly',values=['Auto detect'],width=40)
        self.fx_sheet_combo.pack(side='left',padx=8)

        self._file_group(outer, 'G&L Expanded workbooks (select one or more)', 'gains', [('Excel workbooks','*.xlsx')])
        self._file_group(outer, 'ByStatus holdings workbooks (select one or more)', 'holdings', [('Excel workbooks','*.xlsx')])
        self._file_group(outer, 'Broker PDF statements (select one or more)', 'pdfs', [('PDF files','*.pdf')])

        form = ttk.Frame(outer)
        form.pack(fill='x', pady=(8, 2))
        self.client_label = tk.StringVar(value='Client')
        self.fy_start = tk.StringVar(value='2025')
        self.fa_year = tk.StringVar(value='2025')
        self.auto_fa_year = tk.BooleanVar(value=True)
        self.fy_start.trace_add('write', self.sync_fa_year)
        ttk.Label(form, text='Neutral client label').grid(row=0, column=0, sticky='w', pady=5)
        ttk.Entry(form, textvariable=self.client_label).grid(row=0, column=1, sticky='ew', padx=8, pady=5)
        ttk.Label(form, text='FY start year').grid(row=1, column=0, sticky='w', pady=5)
        ttk.Entry(form, textvariable=self.fy_start, width=10).grid(row=1, column=1, sticky='w', padx=8, pady=5)
        ttk.Label(form, text='Schedule FA calendar year').grid(row=1, column=2, sticky='w', padx=(14, 0), pady=5)
        ttk.Entry(form, textvariable=self.fa_year, width=10).grid(row=1, column=3, sticky='w', padx=8, pady=5)
        ttk.Checkbutton(form,text='Auto-set FA calendar year to FY start year',variable=self.auto_fa_year).grid(row=2,column=1,columnspan=3,sticky='w',padx=8,pady=3)
        form.columnconfigure(1, weight=1)

        output_row = ttk.Frame(outer)
        output_row.pack(fill='x', pady=5)
        self.output_file = tk.StringVar()
        ttk.Label(output_row, text='Save workpaper as', width=32).pack(side='left')
        ttk.Entry(output_row, textvariable=self.output_file).pack(side='left', fill='x', expand=True, padx=8)
        ttk.Button(output_row, text='Choose output…', command=self.choose_output).pack(side='right')

        ttk.Label(outer, text='FY start year 2025 means gains from 1-Apr-2025 to 31-Mar-2026; FA defaults to calendar year 2025 (1-Jan to 31-Dec), and AL declaration uses the FY-end date. Select exact price/FX sheets above when needed. The PDF reader supports the supplied E*TRADE cash-activity layout. Review all imported lines and exceptions.', wraplength=800).pack(anchor='w', pady=(6, 10))

        buttons = ttk.Frame(outer)
        buttons.pack(fill='x', pady=(0, 8))
        self.generate_button = ttk.Button(buttons, text='Generate workpaper', command=self.generate)
        self.generate_button.pack(side='left')
        self.open_button = ttk.Button(buttons, text='Open output folder', command=self.open_output_folder, state='disabled')
        self.open_button.pack(side='left', padx=8)
        self.status = tk.StringVar(value='Ready')
        ttk.Label(buttons, textvariable=self.status).pack(side='right')

        log_frame = ttk.LabelFrame(outer, text='Progress and review messages', padding=6)
        log_frame.pack(fill='both', expand=True)
        self.log = tk.Text(log_frame, height=7, wrap='word', state='disabled')
        scroll = ttk.Scrollbar(log_frame, orient='vertical', command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        self._write('Choose a calculation workbook, then add any matching G&L, ByStatus and PDF source files.')
        self.root.after(100, self.poll_messages)

    def _file_group(self, parent, title, key, filetypes):
        box = ttk.LabelFrame(parent, text=title, padding=6)
        box.pack(fill='x', pady=4)
        listing = tk.Listbox(box, height=2, selectmode='extended', exportselection=False)
        listing.pack(side='left', fill='x', expand=True)
        controls = ttk.Frame(box)
        controls.pack(side='right', padx=(8, 0))
        ttk.Button(controls, text='Add files…', command=lambda: self.add_files(key, filetypes)).pack(fill='x', pady=2)
        ttk.Button(controls, text='Remove selected', command=lambda: self.remove_files(key)).pack(fill='x', pady=2)
        self.file_lists[key] = (listing, [])

    def choose_calculation(self):
        path = filedialog.askopenfilename(title='Select the calculation workbook', filetypes=[('Excel workbooks','*.xlsx'),('All files','*.*')])
        if path:
            self.calc_file.set(path)
            self.refresh_sheet_choices()

    def choose_fx(self):
        path = filedialog.askopenfilename(title='Select optional INR/rate workbook', filetypes=[('Excel workbooks','*.xlsx'),('All files','*.*')])
        if path:
            self.fx_file.set(path)
            self.refresh_fx_sheets()

    def refresh_sheet_choices(self):
        self.price_sheet_list.delete(0,'end')
        try:
            book=load_workbook(self.calc_file.get(),read_only=True,data_only=True)
            for ws in book.worksheets:
                try: head=[str(x or '').strip().lower().replace(' ','') for x in next(ws.iter_rows(min_row=1,max_row=1,values_only=True))]
                except StopIteration: continue
                if any(x in head for x in ('date','pricedate')) and any(x in head for x in ('close/last','closelast','close','closingprice','price')):
                    self.price_sheet_list.insert('end',ws.title)
                    self.price_sheet_list.selection_set('end')
            book.close()
        except Exception as exc:
            messagebox.showwarning('Could not list stock sheets',str(exc))
        self.refresh_fx_sheets()

    def refresh_fx_sheets(self):
        path=self.fx_file.get() or self.calc_file.get()
        choices=['Auto detect']
        if path and Path(path).is_file():
            try:
                book=load_workbook(path,read_only=True,data_only=True)
                choices += [ws.title for ws in book.worksheets]
                book.close()
            except Exception: pass
        self.fx_sheet_combo['values']=choices
        if self.fx_sheet.get() not in choices:self.fx_sheet.set('Auto detect')

    def add_files(self, key, filetypes):
        paths = filedialog.askopenfilenames(title='Select source files', filetypes=filetypes + [('All files','*.*')])
        listing, selected = self.file_lists[key]
        for path in paths:
            if path not in selected:
                selected.append(path)
                listing.insert('end', Path(path).name)

    def remove_files(self, key):
        listing, selected = self.file_lists[key]
        for idx in reversed(listing.curselection()):
            listing.delete(idx)
            del selected[idx]

    def sync_fa_year(self, *_):
        if self.auto_fa_year.get():
            value=self.fy_start.get().strip()
            if value.isdigit(): self.fa_year.set(value)

    def choose_output(self):
        path = filedialog.asksaveasfilename(title='Save generated tax workpaper', initialfile='income_tax_return_working.xlsx', defaultextension='.xlsx', filetypes=[('Excel workbook','*.xlsx')])
        if path: self.output_file.set(path)

    def _write(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text.rstrip() + '\n')
        self.log.see('end')
        self.log.configure(state='disabled')

    def _stage_selected_files(self):
        """Copy only the user-selected files to a temporary folder used for this one run."""
        temp = tempfile.TemporaryDirectory(prefix='tax-workpaper-')
        stage = Path(temp.name)
        selected = [('calculation',self.calc_file.get())]
        for key, role in (('gains','gl'),('holdings','bystatus'),('pdfs','pdf')):
            selected.extend((role,p) for p in self.file_lists[key][1])
        used=set()
        staged={}
        for role, raw_path in selected:
            if not raw_path: continue
            src=Path(raw_path).expanduser().resolve()
            if not src.is_file():
                temp.cleanup()
                raise FileNotFoundError(f'Selected source file no longer exists: {src.name}')
            name=src.name
            target=stage/name
            if name.lower() in used:
                target=stage/f'{role}-{name}'
                suffix=2
                while target.name.lower() in used:
                    target=stage/f'{role}-{suffix}-{name}'; suffix+=1
            used.add(target.name.lower())
            shutil.copy2(src,target)
            staged.setdefault(role, []).append(target)
        return temp, stage, staged

    def generate(self):
        if not self.calc_file.get():
            messagebox.showerror('Select calculation workbook','Choose the calculation workbook that contains FA VALUATION, G&L, dividend, exchangerate and stock-price sheets.')
            return
        missing=[label for key,label in (('gains','G&L Expanded workbook'),('holdings','ByStatus holdings workbook'),('pdfs','broker PDF statement')) if not self.file_lists[key][1]]
        if missing:
            messagebox.showerror('Select all source types','Add at least one '+', '.join(missing)+' before generating the workpaper.')
            return
        output=Path(self.output_file.get()).expanduser() if self.output_file.get() else None
        if output is None or output.suffix.lower()!='.xlsx':
            messagebox.showerror('Choose output file','Choose where to save the .xlsx workpaper.')
            return
        label=self.client_label.get().strip() or 'Client'
        try:
            fy=int(self.fy_start.get().strip()); fa_year=int(self.fa_year.get().strip())
            if not 1900<=fy<=2200 or not 1900<=fa_year<=2200: raise ValueError
        except ValueError:
            messagebox.showerror('Check years','Enter four-digit years for both periods.')
            return
        if output.exists() and not messagebox.askyesno('Replace file?',f'{output.name} already exists. Replace it?'):
            return
        try:
            self.temp_workspace,stage,staged=self._stage_selected_files()
        except Exception as exc:
            messagebox.showerror('Could not stage files',str(exc)); return
        selected_prices=[self.price_sheet_list.get(i) for i in self.price_sheet_list.curselection()]
        command=[sys.executable,str(GENERATOR),'--stock-workbook',str(staged['calculation'][0])]
        if self.fx_file.get().strip():
            fx_src=Path(self.fx_file.get()).expanduser().resolve()
            if not fx_src.is_file():
                self.temp_workspace.cleanup(); self.temp_workspace=None
                messagebox.showerror('INR workbook missing','The selected INR/rate workbook no longer exists.'); return
            fx_target=stage/fx_src.name
            if fx_target.exists(): fx_target=stage/('inr-'+fx_src.name)
            shutil.copy2(fx_src,fx_target); command += ['--inr-workbook',str(fx_target)]
        if selected_prices: command += ['--price-sheets',*selected_prices]
        if self.fx_sheet.get()!='Auto detect': command += ['--fx-sheet',self.fx_sheet.get()]
        command += ['--gl',*[str(p) for p in staged['gl']],'--bystatus',*[str(p) for p in staged['bystatus']],'--pdf',*[str(p) for p in staged['pdf']],'--output',str(output.resolve()),'--client-label',label,'--fy-start',str(fy),'--fa-year',str(fa_year)]
        self.generate_button.configure(state='disabled'); self.open_button.configure(state='disabled')
        self.status.set('Working…')
        self._write(f'Processing {len(list(stage.iterdir()))} selected file(s) for “{label}”.')
        threading.Thread(target=self._run,args=(command,output.resolve(),self.temp_workspace),daemon=True).start()

    def _run(self,command,output,temp_workspace):
        try:
            process=subprocess.Popen(command,cwd=HERE,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True,encoding='utf-8',errors='replace')
            for line in process.stdout: self.messages.put(('log',line.rstrip()))
            code=process.wait()
            self.messages.put(('done',(code,output,temp_workspace)))
        except Exception as exc:
            temp_workspace.cleanup()
            self.messages.put(('failed',str(exc)))

    def poll_messages(self):
        try:
            while True:
                kind,value=self.messages.get_nowait()
                if kind=='log': self._write(value)
                elif kind=='done':
                    code,output,temp_workspace=value
                    temp_workspace.cleanup(); self.temp_workspace=None
                    self.generate_button.configure(state='normal')
                    if code==0 and output.exists():
                        self.result_path=output; self.status.set('Finished — inspect Exceptions and Formula audit')
                        self.open_button.configure(state='normal')
                        self._write(f'Created: {output}')
                        messagebox.showinfo('Workpaper generated',f'Created workbook:\n{output}\n\nReview Exceptions and Formula audit before relying on any figures.')
                    else:
                        self.status.set('Generation failed')
                        self._write('Generation failed. Review the messages and confirm the selected file layouts.')
                        messagebox.showerror('Could not generate','Review the progress messages and verify that the selected calculation workbook and exports are supported.')
                elif kind=='failed':
                    self.generate_button.configure(state='normal'); self.status.set('Generation failed')
                    self._write(value); messagebox.showerror('Could not start generator',value)
        except queue.Empty:
            pass
        self.root.after(100,self.poll_messages)

    def open_output_folder(self):
        if not self.result_path: return
        folder=self.result_path.parent
        try:
            if sys.platform.startswith('win'): os.startfile(folder)
            elif sys.platform=='darwin': subprocess.Popen(['open',str(folder)])
            else: subprocess.Popen(['xdg-open',str(folder)])
        except Exception as exc:
            messagebox.showerror('Could not open folder',str(exc))

if __name__=='__main__':
    root=tk.Tk()
    WorkpaperGUI(root)
    root.mainloop()
