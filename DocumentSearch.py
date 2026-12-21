# -*- coding: utf-8 -*-
"""Local document search, no model or server. Python 3.12 recommended."""
import os, sys, re, json, sqlite3, hashlib, unicodedata, threading, queue, subprocess
from pathlib import Path
from contextlib import closing
from heapq import nsmallest
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from ds_hangul import extract_hwp, extract_hwpx
from ds_match import EXACT, SIMILAR, MATCH_MODES, PhraseMatcher
from ds_office import CACHED_VALUE_SEPARATOR, xlsx_values, extract_docx, extract_xlsx, extract_xls, extract_pptx

APP = Path(os.environ.get('LOCALAPPDATA', str(Path.home() / '.local' / 'share'))) / 'DocumentSearch'
OFFICE_EXTRACTORS = {
    '.hwp': extract_hwp,
    '.hwpx': extract_hwpx,
    '.docx': extract_docx,
    '.xlsx': extract_xlsx,
    '.xls': extract_xls,
    '.pptx': extract_pptx,
}
SUPPORTED = {'.pdf', '.md', '.txt', *OFFICE_EXTRACTORS}
ALL_TYPES = 'All formats'
PHRASE = 'Phrase'
TYPE_OPTIONS = [ALL_TYPES, *(ext[1:].upper() for ext in ('.pdf', '.md', '.txt', *OFFICE_EXTRACTORS))]
MARKER = re.compile(r'^#{1,6}\s+PDF Page\s+(\d+)\s*$', re.M | re.I)
LIMIT = 300
MODE_HINTS = {
    'AND': 'Find all search terms in the same page, section, or cell.',
    'OR': 'Find at least one search term.',
    PHRASE: 'Find the text as typed, including within longer words.',
    EXACT: 'Match a whole cell value in Excel or a standalone phrase in other documents.',
    SIMILAR: 'Show exact matches first, followed by spacing variants, partial matches, and one-character typos.',
}
RESULT_COLUMNS = ('file', 'page', 'snippet')
MATCH_COLUMNS = ('file', 'page', 'match', 'snippet')

# Recognize generated labels in existing indexes without changing document text.
LEGACY_LOCATIONS = (
    (re.compile(r'시트 (.*) · (\d+)행 · ([A-Z]+\d+)', re.DOTALL), r'Sheet \1 · Row \2 · \3'),
    (re.compile(r'구역 (\d+) · 표 (\d+) · (\d+)행 (\d+)열'), r'Section \1 · Table \2 · Row \3, Column \4'),
    (re.compile(r'구역 (\d+) · 문단 (\d+)'), r'Section \1 · Paragraph \2'),
    (re.compile(r'표 (\d+) · (\d+)행'), r'Table \1 · Row \2'),
    (re.compile(r'문단 (\d+)'), r'Paragraph \1'),
    (re.compile(r'슬라이드 (\d+)'), r'Slide \1'),
)
LEGACY_EMPTY_WARNINGS = {
    '추출 가능한 텍스트 없음': 'No extractable text found',
    '텍스트 없음': 'No text found',
}


def english_location(location):
    for pattern, replacement in LEGACY_LOCATIONS:
        if match := pattern.fullmatch(location):
            return match.expand(replacement)
    return location


def english_warning(warning):
    if match := re.fullmatch(r'텍스트 없는 페이지: ([\d, ]+) \(OCR 미적용\)', warning):
        return f'Pages without text: {match[1]} (OCR not performed)'
    return LEGACY_EMPTY_WARNINGS.get(warning, warning)


def display_body(result):
    return CACHED_VALUE_SEPARATOR.join(xlsx_values(result['body'])) if result['file_type'] == '.xlsx' else result['body']

def norm(s):
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', s).casefold()).strip()

def db_for(root):
    APP.mkdir(parents=True, exist_ok=True)
    return APP / (hashlib.sha256(str(root).encode('utf-8')).hexdigest()[:24] + '.sqlite3')

def connect(path):
    c = sqlite3.connect(path, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute('PRAGMA journal_mode=WAL')
    c.executescript('''CREATE TABLE IF NOT EXISTS files(path TEXT PRIMARY KEY, mtime INTEGER, size INTEGER, warning TEXT);
    CREATE TABLE IF NOT EXISTS pages(id INTEGER PRIMARY KEY, path TEXT NOT NULL, page INTEGER, section INTEGER, body TEXT NOT NULL, searchable TEXT NOT NULL, location TEXT NOT NULL DEFAULT '');
    CREATE INDEX IF NOT EXISTS pages_path ON pages(path);''')
    # Old PDF/MD/TXT rows keep their existing page or section labels and FTS row ids.
    if 'location' not in {row['name'] for row in c.execute('PRAGMA table_info(pages)')}:
        with c:
            c.execute('BEGIN IMMEDIATE')
            if 'location' not in {row['name'] for row in c.execute('PRAGMA table_info(pages)')}:
                c.execute("ALTER TABLE pages ADD COLUMN location TEXT NOT NULL DEFAULT ''")
    try:
        c.execute("CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(searchable, tokenize='trigram')")
        # Repair a missing index if this database was previously used without FTS5.
        if c.execute('SELECT count(*) FROM pages_fts').fetchone()[0] != c.execute('SELECT count(*) FROM pages').fetchone()[0]:
            with c:
                c.execute('BEGIN IMMEDIATE')
                c.execute('DELETE FROM pages_fts')
                c.execute('INSERT INTO pages_fts(rowid,searchable) SELECT id,searchable FROM pages')
        c.commit()
        return c, True
    except sqlite3.OperationalError as e:
        if 'no such module' not in str(e).lower() and 'no such tokenizer' not in str(e).lower():
            c.close(); raise
        c.commit(); return c, False

def extract(path):
    suffix = path.suffix.lower()
    office_extractor = OFFICE_EXTRACTORS.get(suffix)
    if office_extractor is not None:
        rows = [
            (0, number, text, location)
            for number, (location, text) in enumerate(office_extractor(path), 1)
            if text.strip()
        ]
        return rows, '' if rows else 'No extractable text found'
    if suffix == '.pdf':
        import pymupdf
        rows = []; blank = []
        with pymupdf.open(str(path)) as doc:
            if doc.needs_pass: raise ValueError('Password-protected PDF')
            for n, p in enumerate(doc, 1):
                text = p.get_text('text', sort=True).strip()
                if text: rows.append((n, 0, text))
                else: blank.append(n)
        warn = ('Pages without text: ' + ', '.join(map(str, blank)) + ' (OCR not performed)') if blank else ''
        return rows, warn
    data = path.read_bytes()
    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        if data.startswith((b'\xff\xfe', b'\xfe\xff')): text = data.decode('utf-16')
        else: text = data.decode('cp949')
    matches = list(MARKER.finditer(text)) if suffix == '.md' else []
    if matches:
        rows = []
        if text[:matches[0].start()].strip(): rows.append((0, 0, text[:matches[0].start()].strip()))
        for i, m in enumerate(matches):
            part = text[m.end():matches[i+1].start() if i+1 < len(matches) else len(text)].strip()
            if part: rows.append((int(m.group(1)), 0, part))
        return rows, '' if rows else 'No text found'
    # No known page markers: overlapping text blocks; do not invent page numbers.
    rows = []; start = 0; section = 1
    while start < len(text):
        end = min(start + 6000, len(text))
        if end < len(text):
            br = text.rfind('\n', start + 4000, end)
            if br > start: end = br + 1
        body = text[start:end].strip()
        if body: rows.append((0, section, body)); section += 1
        if end == len(text): break
        start = max(start+1, end-300)
    return rows, '' if rows else 'No text found'

def remove_pages(c, fts, path):
    if fts: c.execute('DELETE FROM pages_fts WHERE rowid IN (SELECT id FROM pages WHERE path=?)', (path,))
    c.execute('DELETE FROM pages WHERE path=?', (path,))

def scan(root, db, progress=lambda s:None):
    errors=[]; seen=set(); counts={'new':0,'unchanged':0,'deleted':0,'failed':0}; traversal_errors=[]
    if not root.is_dir(): raise ValueError('The document folder is unavailable.')
    c, fts = connect(db)
    with closing(c):
        old={r['path']:r for r in c.execute('SELECT * FROM files')}
        for folder, dirs, names in os.walk(root, onerror=lambda e:traversal_errors.append(str(e)), followlinks=False):
            dirs[:] = sorted(d for d in dirs if not (Path(folder)/d).is_symlink())
            for name in sorted(names):
                p=Path(folder)/name
                if p.suffix.lower() not in SUPPORTED or p.is_symlink(): continue
                key=str(p); seen.add(key)
                try:
                    st=p.stat(); rec=old.get(key)
                    if rec and rec['mtime']==st.st_mtime_ns and rec['size']==st.st_size:
                        counts['unchanged']+=1
                        if rec['warning']: errors.append(f'{name}: {english_warning(rec["warning"])}')
                        continue
                    progress('Indexing: '+name)
                    rows, warn=extract(p)
                    end=p.stat()
                    if (st.st_mtime_ns,st.st_size)!=(end.st_mtime_ns,end.st_size): raise ValueError('The file changed during indexing. Refresh to retry.')
                    with c:
                        remove_pages(c, fts, key)
                        for pg, sec, body, *position in rows:
                            location = position[0] if position else ''
                            searchable = norm(f'{body}\n{location}') if p.suffix.lower() in {'.xlsx', '.xls'} else norm(body)
                            cur=c.execute('INSERT INTO pages(path,page,section,body,searchable,location) VALUES(?,?,?,?,?,?)',(key,pg,sec,body,searchable,location))
                            if fts: c.execute('INSERT INTO pages_fts(rowid,searchable) VALUES(?,?)',(cur.lastrowid,searchable))
                        c.execute('INSERT OR REPLACE INTO files VALUES(?,?,?,?)',(key,st.st_mtime_ns,st.st_size,warn))
                    counts['new']+=1
                    if warn: errors.append(f'{name}: {warn}')
                except Exception as e:
                    counts['failed']+=1; errors.append(f'{name}: {e} (excluded from search until the next refresh)')
                    with c:
                        remove_pages(c, fts, key)
                        c.execute('DELETE FROM files WHERE path=?',(key,))
        if traversal_errors:
            errors.extend(traversal_errors)
            errors.append('Index entries for missing files were kept because some folders could not be scanned.')
        else:
            with c:
                for key in old.keys()-seen:
                    remove_pages(c,fts,key); c.execute('DELETE FROM files WHERE path=?',(key,)); counts['deleted']+=1
        totals=c.execute('SELECT count(*) FROM files').fetchone()[0],c.execute('SELECT count(*) FROM pages').fetchone()[0]
    return counts, totals, errors, fts

def search_matches(c, phrase, mode, suffix):
    matcher = PhraseMatcher(phrase, mode)
    conditions, args = [], []
    if mode == EXACT:
        conditions.append('instr(searchable, ?) > 0')
        args.append(phrase)
    if suffix:
        conditions.append('lower(substr(path, ?)) = ?')
        args.extend((-len(suffix), suffix))
    sql = 'SELECT id,path,page,section,body,searchable,location FROM pages'
    if conditions:
        sql += ' WHERE ' + ' AND '.join(conditions)
    rows = c.execute(sql, args)
    count = 0

    def hits():
        nonlocal count
        for row in rows:
            file_name = row['path'].lower()
            if file_name.endswith(('.xls', '.xlsx')):
                body = row['body']
                values = xlsx_values(body) if file_name.endswith('.xlsx') else (body,)
                matches = (matcher.find(norm(value), whole_cell=True) for value in values)
                hit = min((match for match in matches if match is not None), default=None)
            else:
                hit = matcher.find(row['searchable'])
            if hit is None:
                continue
            count += 1
            result = dict(row)
            result.update(
                file_type=Path(row['path']).suffix.lower(),
                match_type=EXACT if hit.rank == 0 else SIMILAR,
                matched_text=hit.text,
            )
            order = (hit.rank, row['path'], row['page'] or 0, row['section'] or 0, row['id'])
            yield order, result

    top = nsmallest(LIMIT, hits(), key=lambda item: item[0])
    return [result for _, result in top], count


def search(db, terms, mode, file_type=None):
    terms=list(dict.fromkeys(norm(t) for t in terms if norm(t)))
    if not terms: return [],0
    suffix = '.' + file_type.strip().lower().lstrip('.') if file_type else None
    if suffix is not None and suffix not in SUPPORTED:
        return [], 0
    c, fts=connect(db)
    with closing(c):
        if mode in MATCH_MODES:
            return search_matches(c, ' '.join(terms), mode, suffix)
        long=[t for t in terms if len(t)>=3]; short=[t for t in terms if len(t)<3]; rank={}
        if fts and long:
            expr=' OR '.join('"'+t.replace('"','""')+'"' for t in long)
            rank_sql = 'SELECT pages_fts.rowid,bm25(pages_fts) FROM pages_fts WHERE pages_fts MATCH ?'
            rank_args = [expr]
            if suffix:
                rank_sql += ' AND pages_fts.rowid IN (SELECT id FROM pages WHERE lower(substr(path, ?)) = ?)'
                rank_args.extend((-len(suffix), suffix))
            rank={r[0]:r[1] for r in c.execute(rank_sql, rank_args)}
        clauses=['instr(searchable,?)>0' for _ in terms]
        join=' AND ' if mode=='AND' else ' OR '
        # Verify literal substring matches in SQL. FTS ranks long terms; short terms also work.
        where='('+join.join(clauses)+')'; args=list(terms)
        if fts and long and (mode=='AND' or not short):
            where+=' AND id IN (SELECT rowid FROM pages_fts WHERE pages_fts MATCH ?)'; args.append(expr)
        if suffix:
            where += ' AND lower(substr(path, ?)) = ?'
            args.extend((-len(suffix), suffix))
        rows=c.execute('SELECT id,path,page,section,body,searchable,location FROM pages WHERE '+where,args)
        results=[]
        for r in rows:
            matches=sum(t in r['searchable'] for t in terms)
            result = dict(r)
            result['file_type'] = Path(r['path']).suffix.lower()
            results.append((-matches,rank.get(r['id'],0.0),r['path'],r['page'],r['section'],result))
        results.sort(key=lambda x:x[:5])
        return [r[-1] for r in results[:LIMIT]], len(results)

def convert_pdf(pdf):
    import pymupdf
    import pymupdf4llm
    # Use PyMuPDF's text and table conversion without loading a layout model or OCR.
    pymupdf4llm.use_layout(False)
    with pymupdf.open(str(pdf)) as doc:
        if doc.needs_pass:
            raise ValueError('Password-protected PDF')
        pages=pymupdf4llm.to_markdown(doc, page_chunks=True)
    if not isinstance(pages,list) or not any(p.get('text','').strip() for p in pages): raise ValueError('No extractable text found. Scanned pages may require OCR.')
    content='# '+pdf.stem+'\n<!-- source-pdf: '+json.dumps(pdf.name,ensure_ascii=False)+' -->\n'+''.join(f'\n## PDF Page {i}\n\n'+p.get('text','')+'\n' for i,p in enumerate(pages,1))
    out=pdf.with_suffix('.md'); n=1
    while True:
        try:
            with out.open('x',encoding='utf-8') as f: f.write(content)
            break
        except FileExistsError:
            out=pdf.with_name(f'{pdf.stem}_{n}.md'); n+=1
    blanks=[str(i) for i,p in enumerate(pages,1) if not p.get('text','').strip()]
    return out, (' (Blank pages: '+', '.join(blanks)+')') if blanks else ''

def open_file(path):
    if sys.platform=='win32': os.startfile(str(path))
    elif sys.platform=='darwin': subprocess.Popen(['open',str(path)])
    else: subprocess.Popen(['xdg-open',str(path)])

class App:
    def __init__(self, win):
        self.win=win; self.root=None; self.db=None; self.busy=False; self.q=queue.Queue(); self.results=[]; self.terms=[]; self.warnings=[]
        win.title('DocumentSearch v0.3 | Offline Document Search'); win.geometry('1080x740'); win.minsize(760,530)
        style=ttk.Style(); style.configure('Treeview',rowheight=29); style.configure('Header.TLabel',font=('Malgun Gothic',15,'bold'))
        frame=ttk.Frame(win,padding=15); frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='DocumentSearch',style='Header.TLabel').pack(anchor='w')
        ttk.Label(frame,text='PDF · Markdown · TXT · HWP · HWPX · DOCX · XLSX · XLS · PPTX').pack(anchor='w',pady=(2,12))
        bar=ttk.Frame(frame); bar.pack(fill='x',pady=4); ttk.Label(bar,text='Document folder').pack(side='left')
        self.folder=tk.StringVar(value='Choose a folder to search'); ttk.Entry(bar,textvariable=self.folder,state='readonly').pack(side='left',fill='x',expand=True,padx=8)
        self.choose=ttk.Button(bar,text='Choose folder',command=self.select); self.choose.pack(side='left'); self.refresh=ttk.Button(bar,text='Refresh index',command=self.scan); self.refresh.pack(side='left',padx=5)
        self.convert=ttk.Button(bar,text='PDF to Markdown',command=self.convert_files); self.convert.pack(side='left')
        bar=ttk.Frame(frame); bar.pack(fill='x',pady=7)
        self.query=tk.StringVar(); entry=ttk.Entry(bar,textvariable=self.query); entry.pack(side='left',fill='x',expand=True); entry.bind('<Return>',lambda e:self.do_search())
        self.mode = tk.StringVar(value='AND')
        self.mode_filter = ttk.Combobox(bar, values=list(MODE_HINTS), textvariable=self.mode, state='readonly', width=15)
        self.mode_filter.pack(side='left', padx=5)
        self.file_type = tk.StringVar(value=ALL_TYPES)
        ttk.Label(bar, text='File type').pack(side='left', padx=(4, 0))
        self.type_filter = ttk.Combobox(bar, values=TYPE_OPTIONS, textvariable=self.file_type, state='readonly', width=12)
        self.type_filter.pack(side='left', padx=(4, 6))
        self.type_filter.bind('<<ComboboxSelected>>', lambda event: self.do_search())
        self.searchbtn=ttk.Button(bar,text='Search',command=self.do_search); self.searchbtn.pack(side='left')
        self.mode_hint = tk.StringVar(value=MODE_HINTS['AND'])
        hint = ttk.Label(frame, textvariable=self.mode_hint)
        hint.pack(anchor='w', fill='x')
        frame.bind('<Configure>', lambda event: hint.configure(wraplength=max(event.width - 30, 1)))
        self.mode.trace_add('write', lambda *_: self.mode_hint.set(MODE_HINTS.get(self.mode.get(), '')))
        pane=ttk.Panedwindow(frame,orient='vertical'); pane.pack(fill='both',expand=True,pady=8)
        upper=ttk.Frame(pane); pane.add(upper,weight=3); lower=ttk.Frame(pane); pane.add(lower,weight=4)
        self.tree=ttk.Treeview(upper,columns=MATCH_COLUMNS,displaycolumns=RESULT_COLUMNS,show='headings',selectmode='browse')
        for col,title,width in [('file','Document / Relative path',270),('page','Location',225),('match','Match type',110),('snippet','Matched text',540)]:
            self.tree.heading(col,text=title); self.tree.column(col,width=width,minwidth=60,stretch=col in {'file', 'snippet'})
        sb=ttk.Scrollbar(upper,orient='vertical',command=self.tree.yview); self.tree.configure(yscrollcommand=sb.set); sb.pack(side='right',fill='y'); self.tree.pack(fill='both',expand=True)
        self.tree.bind('<<TreeviewSelect>>',self.preview); self.tree.bind('<Double-1>',lambda e:self.open_selected())
        self.location=tk.StringVar(value='Select a search result to preview the document text.'); self.location_label=ttk.Label(lower,textvariable=self.location); self.location_label.pack(anchor='w',fill='x')
        lower.bind('<Configure>', lambda event: self.location_label.configure(wraplength=max(event.width - 10, 1)))
        body=ttk.Frame(lower); body.pack(fill='both',expand=True,pady=5); self.text=tk.Text(body,wrap='word',font=('Malgun Gothic',11),state='disabled',padx=8,pady=8); self.text.tag_configure('hit',background='#ffe18b',foreground='#181818')
        sc=ttk.Scrollbar(body,command=self.text.yview); self.text.configure(yscrollcommand=sc.set); sc.pack(side='right',fill='y'); self.text.pack(fill='both',expand=True)
        actions=ttk.Frame(lower); actions.pack(fill='x'); ttk.Button(actions,text='Open document',command=self.open_selected).pack(side='left'); ttk.Button(actions,text='Open source PDF',command=lambda:self.open_selected(True)).pack(side='left',padx=5); ttk.Button(actions,text='Copy preview',command=self.copy).pack(side='left'); ttk.Button(actions,text='Index warnings',command=self.show_warnings).pack(side='right')
        self.status=tk.StringVar(value='Ready'); ttk.Label(frame,textvariable=self.status,wraplength=950).pack(anchor='w',fill='x'); self.win.after(100,self.poll)
        try:
            s=json.loads((APP/'settings.json').read_text(encoding='utf-8')); p=Path(s['root'])
            if p.is_dir(): self.set_root(p)
        except (OSError,ValueError,KeyError,TypeError): pass
    def set_root(self,p):
        self.root=p.resolve(); self.folder.set(str(self.root)); self.db=db_for(self.root); self.clear(); self.scan()
        try: (APP/'settings.json').write_text(json.dumps({'root':str(self.root)},ensure_ascii=False),encoding='utf-8')
        except OSError as e: messagebox.showwarning('Could not save settings',str(e))
    def select(self):
        if self.busy:return
        p=filedialog.askdirectory(title='Choose a document folder',initialdir=str(self.root or Path.home()));
        if p:self.set_root(Path(p))
    def clear(self):
        self.results=[]; self.tree.delete(*self.tree.get_children()); self.location.set('Select a search result to preview the document text.'); self.text.configure(state='normal'); self.text.delete('1.0','end'); self.text.configure(state='disabled')
    def set_busy(self,value):
        self.busy=value
        for w in (self.choose,self.refresh,self.convert,self.searchbtn): w.configure(state='disabled' if value else 'normal')
        for w in (self.type_filter, self.mode_filter):
            w.configure(state='disabled' if value else 'readonly')
    def start(self,kind,fn):
        if self.busy:return
        self.set_busy(True)
        def worker():
            try:self.q.put((kind,fn()))
            except Exception as e:self.q.put(('error',str(e)))
        threading.Thread(target=worker,daemon=True).start()
    def scan(self):
        if self.busy:return
        if not self.root:messagebox.showinfo('Document folder','Choose a document folder first.');return
        self.clear(); self.status.set('Checking for document changes…'); root,db=self.root,self.db
        self.start('scan',lambda:scan(root,db,lambda s:self.q.put(('progress',s))))
    def do_search(self):
        if self.busy or not self.db:return
        q=self.query.get().strip(); mode=self.mode.get(); terms=[q] if mode in (PHRASE, *MATCH_MODES) else q.split()
        if not q:return
        file_type = self.file_type.get()
        self.clear(); self.terms=terms; self.status.set('Searching…'); db=self.db
        self.tree.configure(displaycolumns=MATCH_COLUMNS if mode in MATCH_MODES else RESULT_COLUMNS)
        self.start('search',lambda:search(db,terms,'AND' if mode==PHRASE else mode, None if file_type == ALL_TYPES else file_type))
    def convert_files(self):
        if self.busy:return
        files=filedialog.askopenfilenames(title='Choose PDF files to convert',filetypes=[('PDF files','*.pdf')]);
        if not files:return
        def work():
            ok=[]; bad=[]
            for f in files:
                p=Path(f); self.q.put(('progress','Converting: '+p.name))
                try:
                    out,warn=convert_pdf(p); ok.append(str(out)+warn)
                except Exception as e:bad.append(p.name+': '+str(e))
            return ok,bad
        self.start('convert',work)
    def poll(self):
        try:
            while True:
                kind,data=self.q.get_nowait()
                if kind=='progress':self.status.set(data);continue
                self.set_busy(False)
                if kind=='error':self.status.set('Error');messagebox.showerror('Error',data)
                elif kind=='scan':
                    ct, total, self.warnings, fts = data
                    engine = 'FTS5' if fts else 'Substring search'
                    self.status.set(
                        f'Documents {total[0]} / Sections {total[1]} | New or changed {ct["new"]} · '
                        f'Unchanged {ct["unchanged"]} · Removed {ct["deleted"]} · Failed {ct["failed"]} | '
                        f'Warnings {len(self.warnings)} | {engine}'
                    )
                elif kind=='search':
                    self.results,total=data
                    for i,r in enumerate(self.results):
                        try:name=str(Path(r['path']).relative_to(self.root))
                        except ValueError:name=r['path']
                        terms = [r['matched_text']] if 'matched_text' in r else self.terms
                        text=re.sub(r'\s+',' ',display_body(r)); positions=[text.casefold().find(t.casefold()) for t in terms]; positions=[p for p in positions if p>=0]; pos=min(positions) if positions else 0; start=max(0,pos-45)
                        snippet=('…' if start else '')+text[start:start+170]+('…' if start+170<len(text) else '')
                        self.tree.insert('','end',iid=str(i),values=(name,self.label(r),r.get('match_type', ''),snippet))
                    self.status.set(f'Matching sections {total} | Showing {len(self.results)}'+(' (narrow your search)' if total>LIMIT else ''))
                    if self.results:self.tree.selection_set('0');self.preview()
                elif kind=='convert':
                    ok,bad=data; self.status.set(f'Converted {len(ok)} · Failed {len(bad)}'); messagebox.showinfo('PDF to Markdown','\n'.join(ok+bad) or 'No conversion results')
                    if self.root:self.scan()
        except queue.Empty:pass
        self.win.after(100,self.poll)
    def label(self, r):
        if location := r.get('location'):
            return english_location(location)
        if r['page']:
            return f'Page {r["page"]}'
        return f'Text section {r["section"]}' if r['section'] else 'Preface'
    def selected(self):
        s=self.tree.selection(); return self.results[int(s[0])] if s else None
    def preview(self,event=None):
        r=self.selected()
        if not r:return
        match_type = r.get('match_type')
        description = f'{Path(r["path"]).name} · {self.label(r)}'
        if match_type:
            description += ' · ' + match_type
        self.location.set(description); self.text.configure(state='normal');self.text.delete('1.0','end');self.text.insert('1.0',display_body(r)); first=None
        terms = [re.escape(r['matched_text']).replace(r'\ ', r'\s+')] if match_type else self.terms
        for term in terms:
            if not term:continue
            start='1.0'; count=tk.IntVar(master=self.win)
            while True:
                pos=self.text.search(term,start,stopindex='end',nocase=True,count=count,regexp=bool(match_type))
                if not pos or not count.get():break
                end=f'{pos}+{count.get()}c';self.text.tag_add('hit',pos,end)
                if first is None or self.text.compare(pos,'<',first):first=pos
                start=end
        self.text.configure(state='disabled');self.text.see(first or '1.0')
    def open_selected(self,pdf=False):
        r=self.selected()
        if not r:return
        p=Path(r['path'])
        if pdf and p.suffix.lower()!='.pdf':
            if p.suffix.lower()!='.md':messagebox.showinfo('Source PDF','This result has no source PDF link.');return
            candidate=p.with_suffix('.pdf')
            try:
                with p.open(encoding='utf-8-sig') as f: head=f.read(2048)
                m=re.search(r'^<!-- source-pdf: (.+) -->$',head,re.M)
                if m:
                    name=json.loads(m.group(1))
                    if isinstance(name,str) and Path(name).name==name and '/' not in name and '\\' not in name and name.lower().endswith('.pdf'):
                        candidate=p.with_name(name)
            except (OSError,ValueError,TypeError):pass
            if not candidate.is_file():messagebox.showinfo('Source PDF','The source PDF could not be found in the same folder.');return
            p=candidate
        try:open_file(p)
        except OSError as e:messagebox.showerror('Could not open document',str(e))
    def copy(self):
        r=self.selected()
        if r:self.win.clipboard_clear();self.win.clipboard_append(f'{r["path"]} | {self.label(r)}\n\n{display_body(r)}');self.status.set('Copied the document location and preview text.')
    def show_warnings(self):
        if not self.warnings:messagebox.showinfo('Index warnings','No warnings recorded.');return
        w=tk.Toplevel(self.win);w.title('Index warnings');w.geometry('750x420');t=tk.Text(w,wrap='word');t.pack(fill='both',expand=True);t.insert('1.0','\n\n'.join(self.warnings));t.configure(state='disabled')

if __name__=='__main__':
    win=tk.Tk(); App(win); win.mainloop()
