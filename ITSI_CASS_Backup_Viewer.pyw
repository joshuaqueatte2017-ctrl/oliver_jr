import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xml.etree.ElementTree as ET
import zlib, pathlib, csv, zipfile
from xml.sax.saxutils import escape
from collections import OrderedDict

def load(path):
    b=pathlib.Path(path).read_bytes()
    for mode in (None,-15,15,31):
        try:
            raw=b if mode is None else zlib.decompress(b,mode)
            root=ET.fromstring(raw); break
        except (ET.ParseError,zlib.error): continue
    else: raise ValueError('Unsupported or damaged backup. Expected XML or DEFLATE-compressed XML.')
    tables=OrderedDict(); ns={'xs':'http://www.w3.org/2001/XMLSchema'}
    for t in root.findall('./xs:schema/xs:element/xs:complexType/xs:choice/xs:element',ns):
        tables[t.attrib['name']]=([c.attrib['name'] for c in t.findall('./xs:complexType/xs:sequence/xs:element',ns)],[])
    for row in root:
        if row.tag.startswith('{http://www.w3.org/2001/XMLSchema}'): continue
        cols,rows=tables.setdefault(row.tag,([],[])); d={c.tag: ''.join(c.itertext()) for c in row}
        for k in d:
            if k not in cols: cols.append(k)
        rows.append(d)
    return tables,raw

def export(path,tables):
    # Standard XLSX package, all source values stored as text to preserve identifiers.
    def col(n):
        s=''
        while n: n,r=divmod(n-1,26); s=chr(65+r)+s
        return s
    def cell(v,i,j):
        return f'<c r="{col(j)}{i}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'
    names=[]
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        for k,(name,(cols,rows)) in enumerate(tables.items(),1):
            if len(rows)>1048575 or len(cols)>16384: raise ValueError('Excel worksheet limit exceeded: '+name)
            if any(len(str(v))>32767 for r in rows for v in r.values()): raise ValueError('Excel cell length limit exceeded: '+name)
            n=''.join('_' if c in '[]:*?/\\' else c for c in name)[:31] or 'Table'; base=n; j=1
            while n.lower() in [x.lower() for x in names]: j+=1; n=base[:26]+str(j)
            names.append(n)
            with z.open(f'xl/worksheets/sheet{k}.xml','w') as f:
                def w(s): f.write(s.encode('utf-8'))
                w('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>')
                for i,vals in enumerate([cols],1): w(f'<row r="{i}">'+''.join(cell(v,i,j) for j,v in enumerate(vals,1))+'</row>')
                for i,r in enumerate(rows,2): w(f'<row r="{i}">'+''.join(cell(r.get(c,''),i,j) for j,c in enumerate(cols,1))+'</row>')
                w('</sheetData></worksheet>')
        z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1,len(names)+1))+'</Types>')
        z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml','<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+''.join(f'<sheet name="{escape(n,{chr(34):"&quot;"})}" sheetId="{i}" r:id="rId{i}"/>' for i,n in enumerate(names,1))+'</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1,len(names)+1))+'</Relationships>')

class App:
    def __init__(self):
        self.root=tk.Tk(); self.root.title('ITSI | WAEC CASS Backup Viewer'); self.root.geometry('1150x720'); self.tables={}; self.raw=b''; self.page=0; self.filtered=[]
        ttk.Label(self.root,text='WAEC CASS BACKUP VIEWER',font=('Segoe UI',22,'bold')).pack(pady=15)
        bar=ttk.Frame(self.root); bar.pack(fill='x',padx=15)
        for label,fn in [('Open backup',self.open),('Export all to Excel',lambda:self.save('all')),('Export selected to Excel',lambda:self.save('one')),('Save XML',lambda:self.save('xml'))]: ttk.Button(bar,text=label,command=fn).pack(side='left',padx=4)
        self.status=tk.StringVar(value='Open a .bak or .xml file. Processing is local and read-only.'); ttk.Label(self.root,textvariable=self.status).pack(anchor='w',padx=20,pady=10)
        pane=ttk.Panedwindow(self.root,orient='horizontal'); pane.pack(fill='both',expand=True,padx=15)
        left=ttk.Frame(pane); right=ttk.Frame(pane); pane.add(left,weight=1); pane.add(right,weight=5)
        self.lst=tk.Listbox(left,width=32,exportselection=False); self.lst.pack(fill='both',expand=True); self.lst.bind('<<ListboxSelect>>',lambda e:self.refresh())
        self.query=tk.StringVar(); ttk.Entry(right,textvariable=self.query).pack(fill='x'); self.query.trace_add('write',lambda *a:self.refresh())
        ttk.Label(right,text='Search all fields in selected table').pack(anchor='w')
        frame=ttk.Frame(right); frame.pack(fill='both',expand=True); self.tree=ttk.Treeview(frame,show='headings'); self.tree.grid(row=0,column=0,sticky='nsew'); frame.rowconfigure(0,weight=1); frame.columnconfigure(0,weight=1)
        for orient,cmd,loc in [('vertical',self.tree.yview,{'row':0,'column':1,'sticky':'ns'}),('horizontal',self.tree.xview,{'row':1,'column':0,'sticky':'ew'})]:
            sb=ttk.Scrollbar(frame,orient=orient,command=cmd); sb.grid(**loc); self.tree.configure(**{('y' if orient=='vertical' else 'x')+'scrollcommand':sb.set})
        nav=ttk.Frame(right); nav.pack(fill='x'); ttk.Button(nav,text='Previous',command=lambda:self.move(-1)).pack(side='left'); ttk.Button(nav,text='Next',command=lambda:self.move(1)).pack(side='left'); self.info=tk.StringVar(); ttk.Label(nav,textvariable=self.info).pack(side='left',padx=10)
        ttk.Label(self.root,text='Powered by I.T. Services International (ITSI) @ 2026').pack(pady=10)
    def open(self):
        p=filedialog.askopenfilename(filetypes=[('CASS backups','*.bak *.xml'),('All files','*.*')]);
        if not p:return
        try: self.tables,self.raw=load(p)
        except Exception as e: messagebox.showerror('Open failed',str(e));return
        self.lst.delete(0,'end'); self.names=list(self.tables)
        for n in self.names:self.lst.insert('end',f'{n} ({len(self.tables[n][1]):,})')
        self.status.set(f'{pathlib.Path(p).name} | {len(self.names)} tables | {sum(len(r) for c,r in self.tables.values()):,} records'); self.lst.selection_set(0); self.refresh()
    def selected(self): return self.names[self.lst.curselection()[0]] if self.lst.curselection() else None
    def refresh(self):
        n=self.selected()
        if not n:return
        self.cols,rows=self.tables[n]; q=self.query.get().casefold(); self.filtered=[r for r in rows if not q or any(q in v.casefold() for v in r.values())]; self.page=0; self.draw()
    def move(self,d): self.page=max(0,min(self.page+d,max(0,(len(self.filtered)-1)//100))); self.draw() if self.selected() else None
    def draw(self):
        self.tree.delete(*self.tree.get_children()); self.tree['columns']=list(range(len(self.cols)))
        for i,c in enumerate(self.cols):self.tree.heading(i,text=c); self.tree.column(i,width=150,stretch=False)
        start=self.page*100
        for r in self.filtered[start:start+100]:self.tree.insert('','end',values=[r.get(c,'') for c in self.cols])
        self.info.set(f'{start+1 if self.filtered else 0}–{min(start+100,len(self.filtered))} of {len(self.filtered):,}')
    def save(self,mode):
        if not self.tables:return
        if mode=='one' and not self.selected():return
        ext='.xml' if mode=='xml' else '.xlsx'; p=filedialog.asksaveasfilename(defaultextension=ext,filetypes=[(ext, '*'+ext)])
        if not p:return
        try:
            if mode=='xml':pathlib.Path(p).write_bytes(self.raw)
            else:export(p,self.tables if mode=='all' else {self.selected():self.tables[self.selected()]})
            messagebox.showinfo('Export complete',p)
        except Exception as e:messagebox.showerror('Export failed',str(e))
if __name__=='__main__': App().root.mainloop()
