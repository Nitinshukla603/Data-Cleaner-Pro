"""DATA CLEANER PRO v2 - Premium CSV / Excel cleaning and charting GUI

Install: python -m pip install pandas matplotlib openpyxl xlrd pillow
Run:     python data_cleaner_pro_v2.py
"""
import os, re, tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
import pandas as pd
import matplotlib
matplotlib.use('TkAgg')
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.ticker import MaxNLocator
from PIL import Image, ImageTk

BG='#0B1120'; SIDEBAR='#101A2E'; PANEL='#14213A'; PANEL2='#1B2B49';
BORDER='#263957'; TEXT='#F1F5F9'; MUTED='#94A3B8'; ACCENT='#38BDF8'
GREEN='#34D399'; ORANGE='#FBBF24'; RED='#FB7185'; PURPLE='#A78BFA'

class DataCleanerPro:
    def __init__(self, root):
        self.root=root; root.title('Data Cleaner Pro | Data Quality & Analytics')
        root.geometry('1420x900'); root.minsize(1050,680); root.configure(bg=BG)
        self.original_df=None; self.df=None; self.file_path=None; self.quality_report={}
        self.chart_canvas=None; self.chart_figure=None; self.chart_toolbar=None
        self.imported_chart_image=None; self.imported_chart_label=None; self._resize_job=None
        self._configure_styles(); self._build_layout(); self.show_overview()

    def _configure_styles(self):
        s=ttk.Style(); s.theme_use('clam')
        s.configure('TCombobox',fieldbackground=PANEL2,background=PANEL2,foreground=TEXT,arrowcolor=TEXT,padding=6)
        s.map('TCombobox',fieldbackground=[('readonly',PANEL2)],foreground=[('readonly',TEXT)])
        s.configure('Treeview',background='#0F1B30',fieldbackground='#0F1B30',foreground=TEXT,rowheight=28,borderwidth=0,font=('Segoe UI',9))
        s.configure('Treeview.Heading',background=PANEL2,foreground=TEXT,relief='flat',font=('Segoe UI',9,'bold'),padding=7)
        s.map('Treeview',background=[('selected','#164E73')],foreground=[('selected','#FFFFFF')])

    def _build_layout(self):
        self.root.grid_rowconfigure(0,weight=1); self.root.grid_columnconfigure(1,weight=1)
        self.sidebar=tk.Frame(self.root,bg=SIDEBAR,width=225); self.sidebar.grid(row=0,column=0,sticky='nsw'); self.sidebar.grid_propagate(False)
        brand=tk.Frame(self.sidebar,bg=SIDEBAR); brand.pack(fill='x',padx=20,pady=(25,30))
        tk.Label(brand,text='◆  DATA CLEANER',bg=SIDEBAR,fg=ACCENT,font=('Segoe UI',15,'bold')).pack(anchor='w')
        tk.Label(brand,text='PRO  /  ANALYTICS STUDIO',bg=SIDEBAR,fg=MUTED,font=('Segoe UI',8,'bold')).pack(anchor='w',pady=(5,0))
        for label,cmd,num in [('Overview',self.show_overview,'01'),('Data Preview',self.show_preview,'02'),('Clean Data',self.show_cleaning,'03'),('Visualize',self.show_charts,'04'),('Export Center',self.show_export,'05')]: self._nav(label,cmd,num)
        foot=tk.Frame(self.sidebar,bg=SIDEBAR); foot.pack(side='bottom',fill='x',padx=18,pady=20)
        tk.Label(foot,text='LOCAL PROCESSING',bg=SIDEBAR,fg=GREEN,font=('Segoe UI',8,'bold')).pack(anchor='w')
        tk.Label(foot,text='Your files stay on this computer.',bg=SIDEBAR,fg=MUTED,font=('Segoe UI',8)).pack(anchor='w',pady=5)
        self.main=tk.Frame(self.root,bg=BG); self.main.grid(row=0,column=1,sticky='nsew',padx=22,pady=18)
        self.main.grid_rowconfigure(1,weight=1); self.main.grid_columnconfigure(0,weight=1)
        header=tk.Frame(self.main,bg=BG); header.grid(row=0,column=0,sticky='ew',pady=(0,14)); header.grid_columnconfigure(0,weight=1)
        self.page_title=tk.Label(header,text='Overview',bg=BG,fg=TEXT,font=('Segoe UI',21,'bold')); self.page_title.grid(row=0,column=0,sticky='w')
        self.file_status=tk.Label(header,text='NO DATASET LOADED',bg=BG,fg=MUTED,font=('Segoe UI',9,'bold')); self.file_status.grid(row=0,column=1,sticky='e')
        self.content=tk.Frame(self.main,bg=BG); self.content.grid(row=1,column=0,sticky='nsew'); self.content.grid_rowconfigure(0,weight=1); self.content.grid_columnconfigure(0,weight=1)

    def _nav(self,label,cmd,num):
        tk.Button(self.sidebar,text=f'  {num}     {label}',command=cmd,anchor='w',bg=SIDEBAR,fg='#CBD5E1',activebackground=PANEL2,activeforeground=TEXT,relief='flat',bd=0,font=('Segoe UI',10,'bold'),padx=16,pady=13,cursor='hand2').pack(fill='x',padx=9,pady=2)
    def _clear(self,title):
        for w in self.content.winfo_children(): w.destroy()
        self.page_title.config(text=title)
    def _panel(self,parent,title=None,subtitle=None):
        f=tk.Frame(parent,bg=PANEL,highlightbackground=BORDER,highlightthickness=1)
        if title: tk.Label(f,text=title,bg=PANEL,fg=TEXT,font=('Segoe UI',11,'bold')).pack(anchor='w',padx=15,pady=(12,2))
        if subtitle: tk.Label(f,text=subtitle,bg=PANEL,fg=MUTED,font=('Segoe UI',8)).pack(anchor='w',padx=15,pady=(0,9))
        return f
    def _btn(self,parent,text,cmd,color=ACCENT,fg='#07111F'):
        return tk.Button(parent,text=text,command=cmd,bg=color,fg=fg,activebackground=color,activeforeground=fg,relief='flat',bd=0,padx=12,pady=8,cursor='hand2',font=('Segoe UI',8,'bold'))
    def _field(self,parent,label,var,values,width=14):
        box=tk.Frame(parent,bg=PANEL); box.pack(side='left',padx=(0,9),pady=5)
        tk.Label(box,text=label,bg=PANEL,fg=MUTED,font=('Segoe UI',7,'bold')).pack(anchor='w',pady=(0,3))
        cb=ttk.Combobox(box,textvariable=var,values=values,state='readonly',width=width); cb.pack(anchor='w'); return cb

    def show_overview(self):
        self._clear('Overview'); wrap=tk.Frame(self.content,bg=BG); wrap.pack(fill='both',expand=True)
        hero=self._panel(wrap); hero.pack(fill='x',pady=(0,12)); inner=tk.Frame(hero,bg=PANEL); inner.pack(fill='x',padx=22,pady=18)
        tk.Label(inner,text='Turn raw data into reliable insights.',bg=PANEL,fg=TEXT,font=('Segoe UI',20,'bold')).pack(anchor='w')
        tk.Label(inner,text='Import CSV or Excel, inspect quality, clean records, create visualizations and export results.',bg=PANEL,fg=MUTED,font=('Segoe UI',9)).pack(anchor='w',pady=(6,13))
        self._btn(inner,'＋  Select CSV / Excel File',self.load_file).pack(anchor='w')
        cards=tk.Frame(wrap,bg=BG); cards.pack(fill='x',pady=(0,12)); self.metric_labels={}
        for key,label,color in [('rows','TOTAL ROWS',ACCENT),('columns','TOTAL COLUMNS',PURPLE),('missing','MISSING CELLS',ORANGE),('duplicates','DUPLICATE ROWS',RED)]:
            c=tk.Frame(cards,bg=PANEL,highlightbackground=BORDER,highlightthickness=1); c.pack(side='left',fill='both',expand=True,padx=(0,8))
            tk.Label(c,text=label,bg=PANEL,fg=MUTED,font=('Segoe UI',7,'bold')).pack(anchor='w',padx=12,pady=(10,2))
            v=tk.Label(c,text='—',bg=PANEL,fg=color,font=('Segoe UI',21,'bold')); v.pack(anchor='w',padx=12,pady=(0,10)); self.metric_labels[key]=v
        info=self._panel(wrap,'Workflow','Import → Inspect → Clean → Visualize → Export'); info.pack(fill='both',expand=True)
        self.details=tk.Label(info,text='No dataset loaded. Select a CSV or Excel file to begin.',bg=PANEL,fg=MUTED,font=('Segoe UI',10),justify='left'); self.details.pack(anchor='w',padx=16,pady=18)
        if self.df is not None: self._update_details()

    def _update_details(self):
        if self.df is None:return
        size=os.path.getsize(self.file_path)/1024 if self.file_path and os.path.exists(self.file_path) else 0
        txt=f'File: {os.path.basename(self.file_path) if self.file_path else "Imported data"}\nRows: {len(self.df):,}\nColumns: {len(self.df.columns):,}\nFile size: {size:,.1f} KB'
        if hasattr(self,'details') and self.details.winfo_exists(): self.details.config(text=txt,fg=TEXT)
        self._metrics()
    def _metrics(self):
        if self.df is None:return
        vals={'rows':f'{len(self.df):,}','columns':f'{len(self.df.columns):,}','missing':f'{int(self.df.isna().sum().sum()):,}','duplicates':f'{int(self.df.duplicated().sum()):,}'}
        for k,v in vals.items():
            if hasattr(self,'metric_labels') and k in self.metric_labels and self.metric_labels[k].winfo_exists(): self.metric_labels[k].config(text=v)
    def load_file(self):
        p=filedialog.askopenfilename(title='Select data file',filetypes=[('CSV and Excel','*.csv *.xlsx *.xls'),('All files','*.*')])
        if not p:return
        try:
            ext=os.path.splitext(p)[1].lower()
            if ext=='.csv':
                try:d=pd.read_csv(p,low_memory=False)
                except UnicodeDecodeError:d=pd.read_csv(p,encoding='latin-1',low_memory=False)
            else:d=pd.read_excel(p)
            if d.empty and len(d.columns)==0: raise ValueError('This file contains no readable columns.')
            self.original_df=d.copy(); self.df=d.copy(); self.file_path=p; self.quality_report={}; self.file_status.config(text='DATASET LOADED',fg=GREEN)
            self.show_overview(); messagebox.showinfo('Import complete',f'Loaded {len(d):,} rows and {len(d.columns):,} columns.')
        except Exception as e: messagebox.showerror('Import failed',str(e))
    def _require(self):
        if self.df is None: messagebox.showwarning('No dataset','Please import a CSV or Excel file first.'); return False
        return True

    def show_preview(self):
        self._clear('Data Preview')
        if not self._require():return self.show_overview()
        p=self._panel(self.content,'Dataset preview',f'Showing first 500 rows • {len(self.df):,} total rows × {len(self.df.columns):,} columns'); p.pack(fill='both',expand=True)
        holder=tk.Frame(p,bg=PANEL); holder.pack(fill='both',expand=True,padx=12,pady=(0,12)); cols=[str(c) for c in self.df.columns]
        tree=ttk.Treeview(holder,columns=cols,show='headings'); ys=ttk.Scrollbar(holder,orient='vertical',command=tree.yview); xs=ttk.Scrollbar(holder,orient='horizontal',command=tree.xview); tree.configure(yscrollcommand=ys.set,xscrollcommand=xs.set)
        tree.grid(row=0,column=0,sticky='nsew'); ys.grid(row=0,column=1,sticky='ns'); xs.grid(row=1,column=0,sticky='ew'); holder.grid_rowconfigure(0,weight=1); holder.grid_columnconfigure(0,weight=1)
        for c in cols:tree.heading(c,text=c); tree.column(c,width=145,minwidth=85)
        for row in self.df.head(500).itertuples(index=False,name=None):tree.insert('','end',values=['' if pd.isna(x) else str(x) for x in row])

    def show_cleaning(self):
        self._clear('Clean Data')
        if not self._require():return self.show_overview()
        wrap=tk.Frame(self.content,bg=BG); wrap.pack(fill='both',expand=True)
        left=self._panel(wrap,'Cleaning operations','Select the transformations to apply'); left.pack(side='left',fill='both',expand=True,padx=(0,10))
        right=self._panel(wrap,'Missing value strategy','Choose how missing cells should be handled'); right.pack(side='left',fill='both',expand=True)
        self.clean_vars=[]
        for label,default in [('Remove exact duplicate rows',True),('Trim spaces in text values',True),('Standardize column names',True),('Infer numeric and date types',False),('Remove completely empty columns',False)]:
            v=tk.BooleanVar(value=default); self.clean_vars.append(v); tk.Checkbutton(left,text=label,variable=v,bg=PANEL,fg=TEXT,selectcolor=PANEL2,activebackground=PANEL,activeforeground=TEXT,font=('Segoe UI',9),anchor='w').pack(anchor='w',padx=16,pady=9)
        tk.Label(right,text='Missing cell treatment',bg=PANEL,fg=TEXT,font=('Segoe UI',9,'bold')).pack(anchor='w',padx=15,pady=(14,5))
        self.missing_strategy=tk.StringVar(value='Keep missing values')
        ttk.Combobox(right,textvariable=self.missing_strategy,state='readonly',width=36,values=['Keep missing values','Drop rows with missing values','Fill numeric with median, text with mode','Fill all missing values with 0']).pack(anchor='w',padx=15)
        self.clean_status=tk.Label(right,text='Ready to clean.',bg=PANEL,fg=ACCENT,font=('Segoe UI',8,'bold')); self.clean_status.pack(anchor='w',padx=15,pady=14)
        self._btn(right,'✦ Run Data Cleaning',self.run_cleaning,GREEN).pack(anchor='w',padx=15,pady=5); self._btn(right,'↶ Reset to Original',self.reset_data,PANEL2,TEXT).pack(anchor='w',padx=15,pady=5)
    def run_cleaning(self):
        if not self._require():return
        before=self.df.copy(); d=self.df.copy(); actions=[]; dup,trim,cols,infer,empty=[v.get() for v in self.clean_vars]
        if trim:
            for c in d.select_dtypes(include=['object','string']).columns:d[c]=d[c].map(lambda x:x.strip() if isinstance(x,str) else x)
            actions.append('Trimmed text spaces')
        if cols:
            names=[]
            for c in d.columns:
                n=re.sub(r'[^a-z0-9_]+','',re.sub(r'\s+','_',str(c).strip().lower())); names.append(n or 'column')
            seen={}; unique=[]
            for n in names:seen[n]=seen.get(n,0)+1; unique.append(n if seen[n]==1 else f'{n}_{seen[n]}')
            d.columns=unique; actions.append('Standardized column names')
        if empty:d=d.dropna(axis=1,how='all'); actions.append('Removed fully empty columns')
        if dup:
            n=int(d.duplicated().sum()); d=d.drop_duplicates().reset_index(drop=True); actions.append(f'Removed {n:,} duplicate rows')
        if infer:
            for c in d.columns:
                if d[c].dtype=='object':
                    n=pd.to_numeric(d[c],errors='coerce'); valid=d[c].notna().sum()
                    if valid and n.notna().sum()/valid>=.9:d[c]=n
                    else:
                        dt=pd.to_datetime(d[c],errors='coerce');
                        if valid and dt.notna().sum()/valid>=.9:d[c]=dt
            actions.append('Attempted safe type inference')
        strategy=self.missing_strategy.get()
        if strategy=='Drop rows with missing values':d=d.dropna().reset_index(drop=True); actions.append('Dropped rows with missing values')
        elif strategy=='Fill numeric with median, text with mode':
            for c in d.columns:
                if d[c].isna().any():
                    if pd.api.types.is_numeric_dtype(d[c]) and d[c].notna().any():d[c]=d[c].fillna(d[c].median())
                    elif not pd.api.types.is_numeric_dtype(d[c]):
                        m=d[c].mode(dropna=True)
                        if not m.empty:d[c]=d[c].fillna(m.iloc[0])
            actions.append('Filled missing values with median / mode')
        elif strategy=='Fill all missing values with 0':d=d.fillna(0); actions.append('Filled missing values with 0')
        self.df=d; self.quality_report={'file':os.path.basename(self.file_path or ''),'run_at':datetime.now().strftime('%Y-%m-%d %H:%M:%S'),'rows_before':len(before),'rows_after':len(d),'columns_before':len(before.columns),'columns_after':len(d.columns),'missing_before':int(before.isna().sum().sum()),'missing_after':int(d.isna().sum().sum()),'duplicates_before':int(before.duplicated().sum()),'duplicates_after':int(d.duplicated().sum()),'actions':actions}
        self.clean_status.config(text=f'Complete • {len(d):,} rows × {len(d.columns):,} columns',fg=GREEN); self._metrics(); messagebox.showinfo('Cleaning complete','Working dataset updated.\n\n'+'\n'.join('• '+a for a in actions))
    def reset_data(self):
        if self.original_df is not None:self.df=self.original_df.copy(); self.quality_report={}; self._metrics(); self.clean_status.config(text='Restored original imported data.',fg=ORANGE)

    # ---------------- CHARTS: responsive canvas, more chart types, PNG import/export ----------------
    def show_charts(self):
        self._clear('Visualize')
        if not self._require():return self.show_overview()
        controls=self._panel(self.content,'Chart builder','Configure your visualization • The chart area resizes with the window'); controls.pack(fill='x',pady=(0,9))
        row=tk.Frame(controls,bg=PANEL); row.pack(fill='x',padx=14,pady=(0,10))
        cols=[str(c) for c in self.df.columns]; nums=[str(c) for c in self.df.select_dtypes(include='number').columns]
        self.chart_type=tk.StringVar(value='Bar'); self.chart_x=tk.StringVar(value=cols[0]); self.chart_y=tk.StringVar(value=nums[0] if nums else cols[0]); self.chart_agg=tk.StringVar(value='Sum')
        self.chart_top=tk.StringVar(value='20'); self.chart_title=tk.StringVar(value=''); self.chart_rotation=tk.StringVar(value='35')
        self._field(row,'CHART TYPE',self.chart_type,['Bar','Horizontal Bar','Line','Area','Pie','Donut','Histogram','Scatter','Box Plot'],13)
        self._field(row,'X / CATEGORY',self.chart_x,cols,14); self._field(row,'Y / VALUE',self.chart_y,cols,14)
        self._field(row,'AGGREGATION',self.chart_agg,['Sum','Mean','Median','Count','Min','Max'],10)
        self._field(row,'TOP N',self.chart_top,['5','10','15','20','30','50','100','All'],5)
        self._field(row,'X LABEL ANGLE',self.chart_rotation,['0','30','45','60','90'],5)
        actions=tk.Frame(controls,bg=PANEL); actions.pack(fill='x',padx=14,pady=(0,12))
        tk.Label(actions,text='CUSTOM TITLE',bg=PANEL,fg=MUTED,font=('Segoe UI',7,'bold')).pack(side='left',padx=(0,6))
        tk.Entry(actions,textvariable=self.chart_title,bg=PANEL2,fg=TEXT,insertbackground=TEXT,relief='flat',width=28).pack(side='left',ipady=6,padx=(0,10))
        self._btn(actions,'Generate chart',self.generate_chart).pack(side='left',padx=3)
        self._btn(actions,'Import chart PNG',self.import_chart_png,PURPLE).pack(side='left',padx=3)
        self._btn(actions,'Export chart PNG',self.export_chart_png,GREEN).pack(side='left',padx=3)
        self.chart_panel=self._panel(self.content,'Visualization canvas','Use the Matplotlib toolbar to zoom, pan and reset the chart'); self.chart_panel.pack(fill='both',expand=True)
        self.chart_display=tk.Frame(self.chart_panel,bg=PANEL); self.chart_display.pack(fill='both',expand=True,padx=8,pady=(0,8))
        self.chart_placeholder=tk.Label(self.chart_display,text='Choose chart settings, then click Generate chart.\nYou can also import an existing PNG chart.',bg=PANEL,fg=MUTED,font=('Segoe UI',10)); self.chart_placeholder.pack(expand=True)
        self.chart_display.bind('<Configure>',self._on_chart_resize)
    def _on_chart_resize(self,event):
        if self.chart_figure and self.chart_canvas:
            if self._resize_job:self.root.after_cancel(self._resize_job)
            self._resize_job=self.root.after(180,self._resize_figure)
    def _resize_figure(self):
        self._resize_job=None
        if not self.chart_figure or not self.chart_canvas:return
        w=max(5,self.chart_display.winfo_width()-35); h=max(3.2,self.chart_display.winfo_height()-75)
        self.chart_figure.set_size_inches(w/100,h/100,forward=True); self.chart_canvas.draw_idle()
    def _clear_chart_display(self):
        for w in self.chart_display.winfo_children():w.destroy()
        self.chart_canvas=None; self.chart_figure=None; self.imported_chart_image=None; self.imported_chart_label=None
    def generate_chart(self):
        if not self._require():return
        kind,xcol,ycol,agg=self.chart_type.get(),self.chart_x.get(),self.chart_y.get(),self.chart_agg.get()
        try:
            self._clear_chart_display(); fig=Figure(figsize=(10,5.2),dpi=100,facecolor=PANEL); ax=fig.add_subplot(111); ax.set_facecolor(PANEL)
            ax.tick_params(colors=TEXT,labelsize=8); ax.xaxis.label.set_color(TEXT); ax.yaxis.label.set_color(TEXT); ax.title.set_color(TEXT)
            for sp in ax.spines.values():sp.set_color(BORDER)
            title=self.chart_title.get().strip()
            if kind=='Histogram' or kind=='Box Plot':
                vals=pd.to_numeric(self.df[ycol],errors='coerce').dropna()
                if vals.empty:raise ValueError(f'{kind} requires a numeric Y column.')
                if kind=='Histogram':ax.hist(vals,bins=30,edgecolor=BG,alpha=.9); ax.set_xlabel(ycol); ax.set_ylabel('Frequency')
                else:ax.boxplot(vals,patch_artist=True,boxprops={'facecolor':'#256D85','color':ACCENT},medianprops={'color':ORANGE},whiskerprops={'color':TEXT},capprops={'color':TEXT},flierprops={'markerfacecolor':RED,'markeredgecolor':RED}); ax.set_xticks([1]); ax.set_xticklabels([ycol]); ax.set_ylabel(ycol)
                title=title or f'{kind}: {ycol}'
            elif kind=='Scatter':
                xx=pd.to_numeric(self.df[xcol],errors='coerce'); yy=pd.to_numeric(self.df[ycol],errors='coerce'); valid=xx.notna()&yy.notna()
                if not valid.any():raise ValueError('Scatter requires numeric X and Y columns.')
                ax.scatter(xx[valid],yy[valid],alpha=.65); ax.set_xlabel(xcol); ax.set_ylabel(ycol); title=title or f'{ycol} vs {xcol}'
            else:
                d=self.df[[xcol,ycol]].dropna().copy(); d[ycol]=pd.to_numeric(d[ycol],errors='coerce'); d=d.dropna(subset=[ycol])
                if d.empty:raise ValueError('Selected Y column must contain numeric values for this chart.')
                if kind in ('Pie','Donut'):
                    s=d.groupby(xcol)[ycol].sum().nlargest(10)
                    if s.empty:raise ValueError('No values available for this chart.')
                    wedges,_,_=ax.pie(s.values,labels=None if len(s)>7 else [str(v) for v in s.index],autopct='%1.1f%%',startangle=90,pctdistance=.78 if kind=='Donut' else .6,textprops={'color':TEXT,'fontsize':8})
                    if kind=='Donut':ax.add_artist(matplotlib.patches.Circle((0,0),.48,fc=PANEL))
                    if len(s)>7:ax.legend(wedges,[str(v) for v in s.index],loc='center left',bbox_to_anchor=(1,.5),fontsize=7,facecolor=PANEL,labelcolor=TEXT)
                    title=title or f'{kind}: {ycol} by {xcol}'
                else:
                    g=d.groupby(xcol)[ycol]
                    funcs={'Sum':g.sum,'Mean':g.mean,'Median':g.median,'Count':g.count,'Min':g.min,'Max':g.max}; s=funcs[agg]()
                    if kind in ('Bar','Horizontal Bar'):s=s.sort_values(ascending=False)
                    else:s=s.sort_index()
                    n=self.chart_top.get(); s=s.head(100000 if n=='All' else int(n))
                    labels=[str(v) for v in s.index]
                    if kind=='Bar':ax.bar(labels,s.values); ax.set_xlabel(xcol); ax.set_ylabel(f'{agg} of {ycol}'); ax.tick_params(axis='x',labelrotation=int(self.chart_rotation.get()))
                    elif kind=='Horizontal Bar':ax.barh(labels[::-1],s.values[::-1]); ax.set_xlabel(f'{agg} of {ycol}'); ax.set_ylabel(xcol)
                    elif kind=='Line':ax.plot(labels,s.values,marker='o',linewidth=2); ax.set_xlabel(xcol); ax.set_ylabel(f'{agg} of {ycol}'); ax.tick_params(axis='x',labelrotation=int(self.chart_rotation.get()))
                    elif kind=='Area':ax.fill_between(range(len(s)),s.values,alpha=.3); ax.plot(range(len(s)),s.values,linewidth=2); ax.set_xticks(range(len(s))); ax.set_xticklabels(labels,rotation=int(self.chart_rotation.get()),ha='right'); ax.set_xlabel(xcol); ax.set_ylabel(f'{agg} of {ycol}')
                    title=title or f'{kind} chart: {agg} of {ycol} by {xcol}'
            ax.set_title(title,pad=14,fontweight='bold'); ax.grid(axis='y',alpha=.16,color=MUTED); fig.tight_layout()
            self.chart_figure=fig; self.chart_canvas=FigureCanvasTkAgg(fig,master=self.chart_display); self.chart_canvas.draw()
            toolbar_frame=tk.Frame(self.chart_display,bg=PANEL); toolbar_frame.pack(fill='x',side='bottom')
            self.chart_toolbar=NavigationToolbar2Tk(self.chart_canvas,toolbar_frame,pack_toolbar=False); self.chart_toolbar.update(); self.chart_toolbar.pack(side='left')
            widget=self.chart_canvas.get_tk_widget(); widget.pack(fill='both',expand=True)
            self._resize_figure()
        except Exception as e:messagebox.showerror('Chart could not be generated',str(e))
    def import_chart_png(self):
        p=filedialog.askopenfilename(title='Import an existing chart image',filetypes=[('PNG images','*.png'),('Image files','*.png *.jpg *.jpeg *.webp')])
        if not p:return
        try:
            self._clear_chart_display(); im=Image.open(p).convert('RGBA'); im.thumbnail((max(500,self.chart_display.winfo_width()-40),max(350,self.chart_display.winfo_height()-70)),Image.Resampling.LANCZOS)
            self.imported_chart_image=ImageTk.PhotoImage(im); self.imported_chart_label=tk.Label(self.chart_display,image=self.imported_chart_image,bg=PANEL); self.imported_chart_label.pack(expand=True,padx=10,pady=10)
            tk.Label(self.chart_display,text=os.path.basename(p),bg=PANEL,fg=MUTED,font=('Segoe UI',8)).pack(side='bottom',pady=4)
        except Exception as e:messagebox.showerror('Image import failed',f'Could not open this image.\n{e}')
    def export_chart_png(self):
        if self.chart_figure is None:messagebox.showwarning('No generated chart','Generate a chart before exporting it.'); return
        p=filedialog.asksaveasfilename(defaultextension='.png',initialfile='data_visualization.png',filetypes=[('PNG image','*.png')])
        if not p:return
        try:self.chart_figure.savefig(p,dpi=220,facecolor=self.chart_figure.get_facecolor(),bbox_inches='tight'); messagebox.showinfo('Chart exported',f'Chart saved to:\n{p}')
        except Exception as e:messagebox.showerror('Export failed',str(e))

    def show_export(self):
        self._clear('Export Center')
        if not self._require():return self.show_overview()
        wrap=tk.Frame(self.content,bg=BG); wrap.pack(fill='both',expand=True)
        p=self._panel(wrap,'Export cleaned dataset','Save the current working data'); p.pack(fill='x',pady=(0,12))
        tk.Label(p,text=f'{len(self.df):,} rows × {len(self.df.columns):,} columns',bg=PANEL,fg=TEXT).pack(anchor='w',padx=15,pady=8)
        b=tk.Frame(p,bg=PANEL); b.pack(anchor='w',padx=15,pady=(0,14)); self._btn(b,'Export CSV',lambda:self.export_data('csv')).pack(side='left',padx=(0,8)); self._btn(b,'Export Excel',lambda:self.export_data('xlsx'),GREEN).pack(side='left')
        rp=self._panel(wrap,'Data quality report','Latest cleaning run summary'); rp.pack(fill='both',expand=True)
        self.report=tk.Text(rp,bg='#0F1B30',fg=TEXT,insertbackground=TEXT,relief='flat',font=('Consolas',9),height=14,padx=12,pady=10); self.report.pack(fill='both',expand=True,padx=12,pady=10); self.report.insert('1.0',self.report_string()); self.report.config(state='disabled')
        self._btn(rp,'Save quality report (.txt)',self.export_report,PANEL2,TEXT).pack(anchor='w',padx=12,pady=(0,12))
    def report_string(self):
        if not self.quality_report:return f'DATA CLEANER PRO — DATA QUALITY REPORT\n\nNo cleaning run yet.\nRows: {len(self.df):,}\nColumns: {len(self.df.columns):,}\nMissing cells: {int(self.df.isna().sum().sum()):,}\nDuplicate rows: {int(self.df.duplicated().sum()):,}'
        r=self.quality_report; lines=['DATA CLEANER PRO — DATA QUALITY REPORT','='*48,f"Source: {r['file']}",f"Run at: {r['run_at']}",'','BEFORE → AFTER',f"Rows: {r['rows_before']:,} → {r['rows_after']:,}",f"Columns: {r['columns_before']:,} → {r['columns_after']:,}",f"Missing: {r['missing_before']:,} → {r['missing_after']:,}",f"Duplicates: {r['duplicates_before']:,} → {r['duplicates_after']:,}",'','OPERATIONS']+[f'• {x}' for x in r['actions']]; return '\n'.join(lines)
    def export_data(self,kind):
        p=filedialog.asksaveasfilename(defaultextension='.'+kind,initialfile='cleaned_dataset.'+kind,filetypes=[('CSV','*.csv')] if kind=='csv' else [('Excel workbook','*.xlsx')])
        if not p:return
        try:self.df.to_csv(p,index=False,encoding='utf-8-sig') if kind=='csv' else self.df.to_excel(p,index=False,engine='openpyxl'); messagebox.showinfo('Export successful',f'Saved to:\n{p}')
        except Exception as e:messagebox.showerror('Export failed',str(e))
    def export_report(self):
        p=filedialog.asksaveasfilename(defaultextension='.txt',initialfile='data_quality_report.txt',filetypes=[('Text report','*.txt')])
        if not p:return
        try:open(p,'w',encoding='utf-8').write(self.report_string()); messagebox.showinfo('Report saved',f'Saved to:\n{p}')
        except Exception as e:messagebox.showerror('Save failed',str(e))

def main():
    root=tk.Tk(); DataCleanerPro(root); root.mainloop()
if __name__=='__main__':main()
