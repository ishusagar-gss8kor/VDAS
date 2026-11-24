"""Standalone desktop workspace for ETAS DCM assessment and comparison."""

import csv
import os
import queue
import re
import sys
import threading
import traceback
import webbrowser
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import DCM_DFC_Analyzer as engine


APP_NAME = 'Customer DCM Inspector'
PAGE_SIZE = 250
COMPARISON_HEADERS = ('Calibration', 'DCM 1 Value', 'DCM 2 Value', 'Change')


def application_directory():
    return Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent


def resource_path(name):
    return Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent)) / name


def assess_inputs(primary, comparison=None, scope='All calibrations'):
    result = engine.analyze(primary)
    secondary = engine.analyze(comparison) if comparison is not None else None
    rows = engine.compare_calibrations(primary, comparison, scope) if comparison is not None else None
    if rows is not None:
        result['comparison_context'] = engine.comparison_report_context(rows, scope)
    return result, secondary, rows, (primary, comparison)


def report_output_paths(folder, primary, comparison, extension):
    same_name = comparison is not None and primary.stem.casefold() == comparison.stem.casefold()
    paths = [folder / (primary.stem + ('_DCM1' if same_name else '') + '_DFC_Analysis.' + extension)]
    if comparison is not None:
        paths.append(folder / (comparison.stem + ('_DCM2' if same_name else '') + '_DFC_Analysis.' + extension))
        paths.append(folder / (primary.stem + '_vs_' + comparison.stem + '_Calibration_Comparison.' + extension))
    return paths


def export_report_bundle(folder, extension, result, secondary, comparison_rows, loaded_paths, context=None):
    primary, comparison = loaded_paths
    paths = report_output_paths(folder, primary, comparison, extension)
    folder.mkdir(parents=True, exist_ok=True)
    writer = engine.write_excel if extension == 'xlsx' else engine.write_html
    writer(result, paths[0])
    if comparison is not None:
        writer(secondary, paths[1])
        comparison_writer = engine.write_comparison_excel if extension == 'xlsx' else engine.write_comparison_html
        comparison_writer(primary, comparison, comparison_rows, paths[2],
                  context=context or result.get('comparison_context'))
    return paths


def assessment_findings(result):
    findings = []
    for row in result['rows']:
        missing = [label for key, label in (('DTCO_Hex', 'DTCO'),
                                            ('FaultType_Hex', 'fault type')) if not row[key]]
        if missing:
            findings.append(('Review', 'DFC_' + row['DFC'],
                             'Missing or invalid ' + ' and '.join(missing)))
        elif row['PCode_3Byte'] == '0x000000':
            findings.append(('Info', 'DFC_' + row['DFC'], 'Zero PCode (may be intentional)'))
    for row in result['dinh_rows']:
        for pair in row['Inhibitable FIDs and Limit Conditions'].splitlines():
            fid, separator, limit = pair.partition('|')
            if separator and (not fid.strip() or not limit.strip()):
                findings.append(('Review', row['DFC'], 'Unpaired DINH FID / limit: ' + pair))
    if not result['rows']:
        findings.append(('Review', 'Dataset', 'No DFES DTCO / fault-type DFC events found'))
    return findings


def parse_pcode_filter(text):
    codes = set()
    for token in re.split(r'[\s,;]+', text.strip().upper()):
        if not token:
            continue
        if re.fullmatch(r'[PCBU][0-3][0-9A-F]{3}(?:[0-9A-F]{2})?', token):
            value = (('PCBU'.index(token[0]) << 14)
                     | int(token[1:5], 16))
            codes.add(f'{value:04X}' + token[5:])
        else:
            value = token[2:] if token.startswith('0X') else token
            if not re.fullmatch(r'[0-9A-F]{4}(?:[0-9A-F]{2})?', value):
                raise ValueError('Enter 4/6 hex digits or a DTC such as P0133; separate codes with commas or spaces.')
            codes.add(value)
    return codes


def select_rows(rows, query='', status='All', pcodes=''):
    query = query.casefold().strip()
    codes = parse_pcode_filter(pcodes)
    return [row for row in rows
            if (not query or query in ' '.join(map(str, row)).casefold())
            and (not codes or (len(row) > 4 and str(row[4]).upper().removeprefix('0X') in codes)
                 or (len(row) > 4 and str(row[4]).upper().removeprefix('0X')[:4] in codes
                     and bool(row[4])))
            and (status == 'All'
                  or (status in ('Changed', 'Differences only') and row[-1] != 'No change')
                 or (status == 'Value changes only' and row[-1] not in
                     ('No change', 'Only in DCM 1', 'Only in DCM 2', 'Added in DCM 2', 'Removed from DCM 2'))
                 or (status == 'Common labels' and row[-1] not in
                     ('Only in DCM 1', 'Only in DCM 2', 'Added in DCM 2', 'Removed from DCM 2'))
                 or (status == 'Unchanged' and row[-1] == 'No change')
                 or (status in ('Added', 'Only in DCM 2') and row[-1] in ('Added in DCM 2', 'Only in DCM 2'))
                 or (status in ('Removed', 'Only in DCM 1') and row[-1] in ('Removed from DCM 2', 'Only in DCM 1')))]


class DataView(ttk.Frame):
    def __init__(self, parent, headers, comparison=False, pcode_filter=False):
        super().__init__(parent, padding=10)
        self.headers = headers
        self.rows = []
        self.filtered = []
        self.page = 0
        self.sort_column = None
        self.descending = False
        self.pending = None
        self.query = tk.StringVar()
        self.status = tk.StringVar(value='Value changes only' if comparison else 'All')
        self.pcodes = tk.StringVar()
        self.filter_error = tk.StringVar()
        tools = ttk.Frame(self)
        tools.pack(fill='x', pady=(0, 8))
        ttk.Label(tools, text='Search').pack(side='left')
        self.search_entry = ttk.Entry(tools, textvariable=self.query, width=38)
        self.search_entry.pack(side='left', padx=8)
        ttk.Button(tools, text='Clear', command=self.clear_filters).pack(side='left')
        if comparison:
            ttk.Label(tools, text='Calibrations').pack(side='left', padx=(12, 0))
            status = ttk.Combobox(tools, textvariable=self.status, state='readonly', width=19,
                                 values=('All', 'Common labels', 'Differences only', 'Value changes only',
                                     'Unchanged', 'Only in DCM 1', 'Only in DCM 2'))
            status.pack(side='left', padx=8)
            status.bind('<<ComboboxSelected>>', self.refresh)
        ttk.Button(tools, text='Export CSV', command=self.export_csv).pack(side='right')
        if pcode_filter:
            code_tools = ttk.Frame(self)
            code_tools.pack(fill='x', pady=(0, 8))
            ttk.Label(code_tools, text='PCode / DTC').pack(side='left')
            self.pcode_entry = ttk.Entry(code_tools, textvariable=self.pcodes, width=48)
            self.pcode_entry.pack(side='left', padx=8)
            ttk.Label(self, textvariable=self.filter_error, foreground='#a32121',
                      wraplength=800).pack(fill='x')
            self.pcodes.trace_add('write', self.schedule_refresh)
        pane = ttk.Panedwindow(self, orient='vertical')
        pane.pack(fill='both', expand=True)
        table_frame = ttk.Frame(pane)
        pane.add(table_frame, weight=4)
        columns = tuple(str(index) for index in range(len(headers)))
        self.tree = ttk.Treeview(table_frame, columns=columns, show='headings', selectmode='browse')
        for index, header in enumerate(headers):
            self.tree.heading(str(index), text=header, command=lambda col=index: self.sort(col))
            self.tree.column(str(index), width=220 if index == 0 else 260, minwidth=90, stretch=True)
        vertical = ttk.Scrollbar(table_frame, orient='vertical', command=self.tree.yview)
        horizontal = ttk.Scrollbar(table_frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)
        self.tree.tag_configure('changed', background='#fff2d6')
        self.tree.tag_configure('added', background='#e5f4ec')
        self.tree.tag_configure('removed', background='#fde8e8')
        detail_frame = ttk.LabelFrame(pane, text='Selected Record', padding=6)
        pane.add(detail_frame, weight=1)
        self.detail = tk.Text(detail_frame, height=5, wrap='word', font=('Consolas', 10),
                              background='#f6f8f9', relief='flat', state='disabled')
        detail_scroll = ttk.Scrollbar(detail_frame, orient='vertical', command=self.detail.yview)
        self.detail.configure(yscrollcommand=detail_scroll.set)
        self.detail.pack(side='left', fill='both', expand=True)
        detail_scroll.pack(side='right', fill='y')
        footer = ttk.Frame(self)
        footer.pack(fill='x', pady=(8, 0))
        self.count = ttk.Label(footer, text='0 records')
        self.count.pack(side='left')
        self.next_button = ttk.Button(footer, text='Next >', command=lambda: self.move(1))
        self.next_button.pack(side='right')
        self.previous_button = ttk.Button(footer, text='< Previous', command=lambda: self.move(-1))
        self.previous_button.pack(side='right', padx=6)
        self.tree.bind('<<TreeviewSelect>>', self.show_detail)
        self.tree.bind('<Control-c>', self.copy_record)
        self.query.trace_add('write', self.schedule_refresh)
        self.render()

    def set_rows(self, rows):
        self.rows = [tuple(row) for row in rows]
        self.refresh()

    def clear_filters(self):
        self.query.set('')
        self.pcodes.set('')
        self.status.set('All')
        self.refresh()

    def schedule_refresh(self, *_):
        if self.pending:
            self.after_cancel(self.pending)
        self.pending = self.after(180, self.refresh)

    def refresh(self, *_):
        if self.pending:
            self.after_cancel(self.pending)
            self.pending = None
        try:
            self.filtered = select_rows(self.rows, self.query.get(), self.status.get(), self.pcodes.get())
            self.filter_error.set('')
        except ValueError as error:
            self.filtered = []
            self.filter_error.set(str(error))
        if self.sort_column is not None:
            column = self.sort_column
            def sort_key(row):
                value = str(row[column])
                try:
                    return (0, float(value))
                except ValueError:
                    return (1, value.casefold())
            self.filtered.sort(key=sort_key, reverse=self.descending)
        self.page = 0
        self.render()

    def sort(self, column):
        self.descending = not self.descending if self.sort_column == column else False
        self.sort_column = column
        self.refresh()

    def move(self, offset):
        self.page = max(0, min(self.page + offset, max(0, (len(self.filtered) - 1) // PAGE_SIZE)))
        self.render()

    def render(self):
        self.tree.delete(*self.tree.get_children())
        start = self.page * PAGE_SIZE
        for index, row in enumerate(self.filtered[start:start + PAGE_SIZE], start):
            status = str(row[-1]) if row else ''
            row_tag = ''
            if status in ('Added in DCM 2', 'Only in DCM 2'):
                row_tag = 'added'
            elif status in ('Removed from DCM 2', 'Only in DCM 1'):
                row_tag = 'removed'
            elif 'changed' in status.lower() or status == 'Review':
                row_tag = 'changed'
            values = tuple(str(value).replace('\n', '  |  ')[:350] for value in row)
            self.tree.insert('', 'end', iid=str(index), values=values, tags=(row_tag,))
        end = min(start + PAGE_SIZE, len(self.filtered))
        self.count.configure(text=f'{start + 1 if end else 0}-{end} of {len(self.filtered):,} matches'
                                  f' / {len(self.rows):,} records')
        self.previous_button.configure(state='normal' if self.page else 'disabled')
        self.next_button.configure(state='normal' if end < len(self.filtered) else 'disabled')
        self.set_detail('')

    def set_detail(self, text):
        self.detail.configure(state='normal')
        self.detail.delete('1.0', 'end')
        self.detail.insert('1.0', text)
        self.detail.configure(state='disabled')

    def show_detail(self, *_):
        selection = self.tree.selection()
        if selection:
            row = self.filtered[int(selection[0])]
            self.set_detail('\n\n'.join(f'{header}\n{value}' for header, value in zip(self.headers, row)))

    def copy_record(self, *_):
        selection = self.tree.selection()
        if selection:
            self.clipboard_clear()
            self.clipboard_append('\t'.join(map(str, self.filtered[int(selection[0])])))
        return 'break'

    def export_csv(self):
        if not self.filtered:
            messagebox.showinfo(APP_NAME, 'No matching records to export.', parent=self)
            return
        folder = application_directory() / 'reports'
        try:
            folder.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            messagebox.showerror('Cannot create report folder', str(error), parent=self)
            return
        path = filedialog.asksaveasfilename(parent=self, defaultextension='.csv',
                                          filetypes=[('CSV', '*.csv')], initialfile='DFC_records.csv',
                                          initialdir=str(folder))
        if path:
            try:
                with open(path, 'w', newline='', encoding='utf-8-sig') as stream:
                    writer = csv.writer(stream)
                    writer.writerow(self.headers)
                    for row in self.filtered:
                        writer.writerow(["'" + value if isinstance(value, str)
                                         and value.startswith(('=', '+', '-', '@')) else value
                                         for value in row])
            except OSError as error:
                messagebox.showerror('CSV export failed', str(error), parent=self)


class AssessmentStudio:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry('1280x820')
        self.root.minsize(940, 650)
        self.root.protocol('WM_DELETE_WINDOW', self.close)
        self.app_icon = tk.PhotoImage(file=str(resource_path('icon2.png')))
        self.root.iconphoto(True, self.app_icon)
        self.events = queue.Queue()
        self.busy = False
        self.result = None
        self.secondary_result = None
        self.comparison = None
        self.loaded_paths = None
        self.last_html = None
        self.input_path = tk.StringVar()
        self.compare_path = tk.StringVar()
        self.comparison_scope = tk.StringVar(value='All calibrations')
        self.output_path = tk.StringVar(value=str(application_directory() / 'reports'))
        self.status = tk.StringVar(value='Ready')
        self.metrics = tk.StringVar(value='No dataset loaded')
        style = ttk.Style(root)
        style.theme_use('clam')
        style.configure('.', font=('Segoe UI', 10))
        style.configure('TFrame', background='#f3f5f6')
        style.configure('TLabel', background='#f3f5f6', foreground='#24383b')
        style.configure('TButton', padding=(12, 6))
        style.configure('Accent.TButton', background='#007f72', foreground='white')
        style.map('Accent.TButton', background=[('active', '#00685e'), ('disabled', '#a8b8b5')])
        style.configure('Treeview', rowheight=29, background='white', fieldbackground='white')
        style.configure('Treeview.Heading', background='#dfe9e7', foreground='#183d37', padding=8)
        banner = tk.Frame(root, background='#163e38', padx=22, pady=14)
        banner.pack(fill='x')
        factor = max(1, (max(self.app_icon.width(), self.app_icon.height()) + 55) // 56)
        self.header_icon = self.app_icon.subsample(factor, factor)
        tk.Label(banner, image=self.header_icon, background='#163e38').pack(side='left', padx=(0, 12))
        tk.Label(banner, text=APP_NAME, font=('Segoe UI', 21, 'bold'),
                 background='#163e38', foreground='white').pack(side='left')
        paths = ttk.Frame(root, padding=(18, 12))
        paths.pack(fill='x')
        self.path_controls = []
        for index, (label, variable, command) in enumerate((
                ('Primary DCM', self.input_path, lambda: self.browse(False)),
                ('Comparison DCM (optional)', self.compare_path, lambda: self.browse(True)),
                ('Report folder', self.output_path, self.browse_output))):
            ttk.Label(paths, text=label).grid(row=index, column=0, sticky='w', pady=4)
            entry = ttk.Entry(paths, textvariable=variable)
            entry.grid(row=index, column=1, sticky='ew', padx=10, pady=4)
            button = ttk.Button(paths, text='Browse...', command=command)
            button.grid(row=index, column=2, pady=4)
            self.path_controls.extend((entry, button))
        paths.columnconfigure(1, weight=1)
        self.clear_button = ttk.Button(paths, text='Clear comparison', command=lambda: self.compare_path.set(''))
        self.clear_button.grid(row=1, column=3, padx=(8, 0))
        self.path_controls.append(self.clear_button)
        ttk.Label(paths, text='Comparison scope').grid(row=3, column=0, sticky='w', pady=4)
        scope_control = ttk.Combobox(paths, textvariable=self.comparison_scope, state='readonly',
                         values=('All calibrations', 'DSM'), width=24)
        scope_control.grid(row=3, column=1, sticky='w', padx=10, pady=4)
        self.scope_control = scope_control
        actions = ttk.Frame(root, padding=(18, 0, 18, 10))
        actions.pack(fill='x')
        self.run_button = ttk.Button(actions, text='Run Assessment', style='Accent.TButton', command=self.run)
        self.run_button.pack(side='left')
        self.export_buttons = []
        for label, command in (('Export Excel', lambda: self.export('xlsx')),
                               ('Export HTML', lambda: self.export('html')),
                               ('Open HTML', self.open_html)):
            button = ttk.Button(actions, text=label, command=command, state='disabled')
            button.pack(side='left', padx=(8, 0))
            self.export_buttons.append(button)
        ttk.Button(actions, text='Open Report Folder', command=self.open_folder).pack(side='right')
        ttk.Label(root, textvariable=self.metrics, font=('Segoe UI', 11, 'bold'),
                  padding=(20, 8)).pack(fill='x')
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill='both', expand=True, padx=18, pady=(0, 10))
        specifications = (
            ('info', 'DCM Information', ('Field', 'Value')),
            ('inventory', 'Calibrations', engine.INVENTORY_HEADERS),
            ('overview', 'DFC Overview', ('DFC', 'Description', 'DTCO', 'FTB', '3-Byte PCode')),
            ('config', 'DFC Configuration', ('DFC', 'Control Mask', 'Disable Mask', 'DFC Class',
                                             'Static Priority / Tester Visibility')),
            ('dinh', 'DINH Assessment', ('DFC', 'Inhibitable FID / Inhibit Limit Condition', 'FID Count')),
            ('parameters', 'All Parameters', ('DFC', 'Parameter', 'Group', 'Long Name', 'Value', 'Unit', 'Function', 'Text')),
            ('findings', 'Review Findings', ('Level', 'DFC', 'Observation')),
            ('comparison', 'Comparison', COMPARISON_HEADERS),
        )
        self.views = {}
        for key, title, headers in specifications:
            view = DataView(self.notebook, headers, comparison=key == 'comparison',
                            pcode_filter=key == 'overview')
            self.notebook.add(view, text=title)
            self.views[key] = view
        bottom = ttk.Frame(root, padding=(18, 0, 18, 10))
        bottom.pack(fill='x')
        ttk.Label(bottom, textvariable=self.status).pack(side='left')
        self.progress = ttk.Progressbar(bottom, mode='indeterminate', length=170)
        self.progress.pack(side='right')
        self.poll_id = self.root.after(100, self.poll)

    def browse(self, comparison):
        path = filedialog.askopenfilename(parent=self.root, title='Select DCM',
                                         filetypes=[('DCM files', '*.dcm *.DCM'), ('All files', '*.*')])
        if path:
            (self.compare_path if comparison else self.input_path).set(path)

    def browse_output(self):
        path = filedialog.askdirectory(parent=self.root, title='Select report folder')
        if path:
            self.output_path.set(path)

    def set_busy(self, busy, message):
        self.busy = busy
        self.status.set(message)
        for control in self.path_controls + [self.run_button]:
            control.configure(state='disabled' if busy else 'normal')
        self.scope_control.configure(state='disabled' if busy else 'readonly')
        for button in self.export_buttons:
            button.configure(state='normal' if self.result is not None and not busy else 'disabled')
        if not self.last_html:
            self.export_buttons[-1].configure(state='disabled')
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()

    def start_worker(self, operation, task, message):
        if self.busy:
            return
        self.set_busy(True, message)
        def work():
            try:
                self.events.put((operation, task()))
            except Exception:
                self.events.put(('error', traceback.format_exc()))
        threading.Thread(target=work, daemon=True).start()

    def run(self):
        if self.busy:
            return
        primary = Path(self.input_path.get().strip()).expanduser()
        comparison = Path(self.compare_path.get().strip()).expanduser() if self.compare_path.get().strip() else None
        if not primary.is_file() or (comparison is not None and not comparison.is_file()):
            messagebox.showerror('Invalid input', 'Select an existing primary DCM and, optionally, a second DCM.', parent=self.root)
            return
        scope = self.comparison_scope.get()
        def task():
            return assess_inputs(primary, comparison, scope)
        self.start_worker('analysis', task, 'Analyzing dataset' + (' and comparing calibrations...' if comparison else '...'))

    def display_result(self, payload):
        self.result, self.secondary_result, self.comparison, self.loaded_paths = payload
        self.last_html = None
        result = self.result
        self.views['inventory'].set_rows([
            tuple(row[key] for key in engine.INVENTORY_HEADERS) for row in result['calibration_rows']])
        self.views['info'].set_rows(list(result['metadata'].items()) + [
            ('FESTWERT blocks scanned', result['block_count']), ('Analyzed at', result['analyzed_at']),
            ('Primary path', str(self.loaded_paths[0])),
            ('Comparison path', str(self.loaded_paths[1] or 'None'))])
        self.views['overview'].set_rows([
            ('DFC_' + row['DFC'], row['Description'], row['DTCO_Hex'], row['FaultType_Hex'], row['PCode_3Byte'])
            for row in result['rows']])
        self.views['config'].set_rows([
            tuple(row[key] for key in ('DFC', 'Control Mask', 'Disable Mask', 'DFC Class',
                                      'Static Priority and Tester Visibility Class'))
            for row in result['config_summary_rows']])
        self.views['dinh'].set_rows([
            (row['DFC'], row['Inhibitable FIDs and Limit Conditions'], row['FID Count'])
            for row in result['dinh_rows']])
        self.views['parameters'].set_rows([
            tuple(row[key] for key in self.views['parameters'].headers) for row in result['config_rows']])
        findings = assessment_findings(result)
        self.views['findings'].set_rows(findings)
        self.views['comparison'].set_rows([
            tuple(row[key] for key in COMPARISON_HEADERS) for row in (self.comparison or [])])
        text = f"{len(result['calibration_rows']):,} calibrations     {len(result['rows']):,} DFCs     {len(findings):,} review notes"
        if self.comparison is not None:
            coverage = result['comparison_context']
            text += f"     {coverage['Changed shared labels']:,} changed / {coverage['Shared labels']:,} shared labels"
        self.metrics.set(text)
        self.notebook.select(self.views['comparison'] if self.comparison is not None else
                             self.views['overview'] if result['rows'] else self.views['inventory'])
        notice = ('Assessment complete: ' + self.loaded_paths[0].name if result['rows'] else
                  'No DFC mapping labels in this export; calibration inventory is available.')
        if self.comparison is not None and not self.secondary_result['rows']:
            notice += ' DCM 2 has no DFC mappings; its report contains the calibration inventory.'
        self.set_busy(False, notice)

    def export(self, extension):
        if self.busy or self.result is None:
            return
        folder_text = self.output_path.get().strip()
        if not folder_text:
            messagebox.showerror('Report folder required', 'Select a report folder.', parent=self.root)
            return
        folder = Path(folder_text).expanduser()
        primary, comparison = self.loaded_paths
        paths = report_output_paths(folder, primary, comparison, extension)
        comparison_view = self.views['comparison']
        comparison_view.refresh()
        comparison_rows = [dict(zip(COMPARISON_HEADERS, row)) for row in comparison_view.filtered]
        context = dict(self.result.get('comparison_context', {}))
        context.update({'Filter': comparison_view.status.get(), 'Search': comparison_view.query.get() or '(none)'})
        if any(path.exists() for path in paths) and not messagebox.askyesno(
                'Replace reports?', 'Reports already exist. Replace them?', parent=self.root):
            return
        def task():
            return export_report_bundle(folder, extension, self.result, self.secondary_result,
                                        comparison_rows, self.loaded_paths, context)
        self.start_worker('export', task, 'Writing ' + extension.upper() + ' reports...')

    def open_html(self):
        if self.last_html and self.last_html.is_file():
            webbrowser.open(self.last_html.resolve().as_uri())
        else:
            messagebox.showinfo(APP_NAME, 'Export an HTML report first.', parent=self.root)

    def open_folder(self):
        try:
            folder_text = self.output_path.get().strip()
            if not folder_text:
                raise ValueError('Select a report folder first.')
            folder = Path(folder_text).expanduser()
            folder.mkdir(parents=True, exist_ok=True)
            os.startfile(str(folder.resolve()))
        except (OSError, ValueError) as error:
            messagebox.showerror('Cannot open report folder', str(error), parent=self.root)

    def poll(self):
        try:
            operation, payload = self.events.get_nowait()
        except queue.Empty:
            pass
        else:
            try:
                if operation == 'analysis':
                    self.display_result(payload)
                elif operation == 'export':
                    html_paths = [path for path in payload if path.suffix == '.html']
                    if html_paths:
                        self.last_html = html_paths[-1]
                    self.set_busy(False, 'Reports saved to ' + str(payload[0].parent))
                    messagebox.showinfo('Reports exported', '\n'.join(map(str, payload)), parent=self.root)
                else:
                    self.set_busy(False, 'Operation failed; previous results retained')
                    messagebox.showerror('Operation failed', payload, parent=self.root)
            except Exception:
                self.set_busy(False, 'Unable to display results')
                messagebox.showerror(APP_NAME, traceback.format_exc(), parent=self.root)
        self.poll_id = self.root.after(100, self.poll)

    def close(self):
        if self.busy and not messagebox.askyesno('Operation running', 'Exit before the current operation finishes?', parent=self.root):
            return
        self.root.after_cancel(self.poll_id)
        self.root.destroy()


def main():
    if os.name == 'nt':
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('DFC.AssessmentStudio.1')
    root = tk.Tk()
    AssessmentStudio(root)
    root.mainloop()


if __name__ == '__main__':
    main()