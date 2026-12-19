#!/usr/bin/env python3
"""Перо — a local authoring workspace with an embedded paginated PDF proof."""
from __future__ import annotations

import base64
from dataclasses import dataclass
import os
from pathlib import Path
from queue import Empty, SimpleQueue
import shutil
import sys
import tempfile
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import fitz

from pero import Options, ROOT, convert

PAPERS = {"Как в оригинале": "original", "A4": "A4", "A5": "A5"}
BACKGROUNDS = {"Клетка 5 мм": "grid", "Линейка": "lines", "Чистый лист": "plain"}
INKS = {"Синие": "blue", "Чёрные": "black", "Фиолетовые": "purple"}
HANDS = {"Связный курсив": "cursive", "Быстрые заметки": "notes", "Классический": "classic"}
ZOOMS = ("Весь лист", "По ширине", "100%", "125%", "150%", "200%")
BRAND = "#2D4D99"
NAVY = "#172643"
SECONDARY = "#566780"
BORDER = "#D9E1EF"
PAPER_AREA = "#E8EDF5"
WHITE = "#FFFFFF"
SURFACE = "#F5F7FC"
INK_FG = "#24334E"


@dataclass(frozen=True)
class Snapshot:
    source: Path | None
    stamp: tuple[int, int] | None
    text: str
    options: Options


def file_stamp(path: Path):
    stat = path.stat()
    return stat.st_mtime_ns, stat.st_size


def copy_pdf(source: Path, destination: Path):
    if destination.suffix.lower() != ".pdf":
        raise ValueError("Выберите имя с расширением PDF.")
    with tempfile.NamedTemporaryFile(prefix=".pero-", suffix=".pdf", delete=False, dir=destination.parent) as tmp:
        stage = Path(tmp.name)
    try:
        shutil.copyfile(source, stage)
        os.replace(stage, destination)
    finally:
        stage.unlink(missing_ok=True)


class App:
    def __init__(self, root: tk.Tk, load_sample: bool = True):
        self.root = root
        root.title("Перо 1.3 · Рукописные документы")
        root.geometry("1180x805")
        root.minsize(890, 665)
        root.configure(background=SURFACE)
        self.workspace = tempfile.TemporaryDirectory(prefix="pero-desktop-")
        self.base = Path(self.workspace.name)
        self.done = SimpleQueue()
        self.closed = False
        self.exiting = False
        self.source: Path | None = None
        self.doc: fitz.Document | None = None
        self.active: Snapshot | None = None
        self.ready: Snapshot | None = None
        self.proof: Path | None = None
        self.report: dict = {}
        self.sequence = 0
        self.index = 0
        self.tk_image: tk.PhotoImage | None = None
        self.auto_job = None
        self.canvas_job = None
        self.close_after_render = False
        self.picker_on_ready = False
        self.quiet_edits = False
        self.status = tk.StringVar(value="Откройте Word или введите текст.")
        self.banner = tk.StringVar(value="ПРЕДПРОСМОТР")
        self.source_label = tk.StringVar(value="Текст · редактируется в приложении")
        self.pages_label = tk.StringVar(value="— / —")
        self.stats = tk.StringVar(value="После построения здесь будет статистика.")
        self.paper = tk.StringVar(value="Как в оригинале")
        self.background = tk.StringVar(value="Клетка 5 мм")
        self.ink = tk.StringVar(value="Синие")
        self.hand = tk.StringVar(value="Связный курсив")
        self.size = tk.StringVar(value="17")
        self.graph_size = tk.StringVar(value="120")
        self.variation = tk.StringVar(value="0.75")
        self.heading = tk.StringVar(value="")
        self.zoom = tk.StringVar(value=ZOOMS[0])
        self.vector = tk.BooleanVar(value=True)
        self.auto = tk.BooleanVar(value=True)
        self.setup_styles()
        self.build()
        for v in (self.paper,self.background,self.ink,self.hand,self.size,self.graph_size,self.variation,self.heading,self.vector,self.auto):
            v.trace_add("write", self.changed)
        root.bind("<Control-o>",lambda _:(self.pick(),"break")[1])
        root.bind("<Control-s>",lambda _:(self.save(),"break")[1])
        root.bind("<Control-Return>",lambda _:(self.build_preview(),"break")[1])
        root.protocol("WM_DELETE_WINDOW",self.close)
        root.after(85,self.poll)
        if load_sample:
            self.example()
        else:
            self.sync()
            self.render_canvas()

    def setup_styles(self):
        s=ttk.Style(self.root)
        if "clam" in s.theme_names():
            s.theme_use("clam")
        s.configure(".",font=("TkDefaultFont",10),foreground=INK_FG,background=WHITE)
        s.configure("Main.TFrame",background=SURFACE)
        s.configure("White.TFrame",background=WHITE)
        s.configure("Header.TLabel",font=("TkDefaultFont",24,"bold"),foreground=NAVY,background=SURFACE)
        s.configure("Subtitle.TLabel",font=("TkDefaultFont",10),foreground=SECONDARY,background=SURFACE)
        s.configure("Meta.TLabel",font=("TkDefaultFont",9),foreground=SECONDARY,background=WHITE)
        s.configure("CardTitle.TLabel",font=("TkDefaultFont",11,"bold"),foreground=NAVY,background=WHITE)
        s.configure("Badge.TLabel",font=("TkDefaultFont",9,"bold"),foreground=BRAND,background=WHITE)
        s.configure("TButton",background="#F1F4FB",bordercolor=BORDER,padding=(11,6),relief="flat")
        s.map("TButton",background=[("active","#E3EBFB")],foreground=[("disabled","#8794AA")])
        s.configure("Primary.TButton",background=BRAND,foreground=WHITE,bordercolor=BRAND,padding=(13,9),font=("TkDefaultFont",10,"bold"))
        s.map("Primary.TButton",background=[("disabled","#DCE5F5"),("active","#254487")],foreground=[("disabled","#7285A4"),("active",WHITE)])
        s.configure("TEntry",fieldbackground=WHITE,padding=5,bordercolor=BORDER)
        s.configure("TCombobox",fieldbackground=WHITE,padding=4,bordercolor=BORDER,arrowcolor=BRAND)
        s.map("TCombobox",fieldbackground=[("readonly","#F6F8FD")],selectbackground=[("readonly","#F6F8FD")],selectforeground=[("readonly",INK_FG)])
        s.configure("TSpinbox",fieldbackground=WHITE,padding=4,bordercolor=BORDER)
        s.configure("TNotebook",background=WHITE,bordercolor=BORDER)
        s.configure("TNotebook.Tab",padding=(11,6))

    @staticmethod
    def lbl(parent,text,style="CardTitle.TLabel"):
        return ttk.Label(parent,text=text,style=style)

    def build(self):
        layout=ttk.Frame(self.root,padding=(18,13,18,14),style="Main.TFrame")
        layout.pack(fill="both",expand=True)
        top=ttk.Frame(layout,style="Main.TFrame")
        top.pack(fill="x",pady=(0,12))
        title=ttk.Frame(top,style="Main.TFrame")
        title.pack(side="left")
        self.lbl(title,"Перо 1.3","Header.TLabel").pack(anchor="w")
        self.lbl(title,"Рабочее окно для рукописных PDF  ·  Локально, без аккаунта","Subtitle.TLabel").pack(anchor="w")
        self.save_button=ttk.Button(top,text="Сохранить PDF",style="Primary.TButton",command=self.save)
        self.save_button.pack(side="right",pady=8)
        self.refresh_button=ttk.Button(top,text="Обновить предпросмотр",command=self.build_preview)
        self.refresh_button.pack(side="right",padx=(0,8),pady=8)
        body=ttk.Panedwindow(layout,orient="horizontal")
        body.pack(fill="both",expand=True)
        left=ttk.Frame(body,padding=12,style="White.TFrame")
        right=ttk.Frame(body,padding=12,style="White.TFrame")
        body.add(left,weight=4)
        body.add(right,weight=6)
        body.bind("<Map>",lambda _ : self.root.after_idle(lambda: body.sashpos(0, max(365,min(465,int(body.winfo_width()*.40))))),add="+")
        left.columnconfigure(0,weight=1)
        left.rowconfigure(3,weight=1)
        self.lbl(left,"01   Источник").grid(row=0,column=0,sticky="w")
        sourcebar=ttk.Frame(left,style="White.TFrame")
        sourcebar.grid(row=1,column=0,sticky="ew",pady=(7,5))
        ttk.Button(sourcebar,text="Открыть Word / TXT",command=self.pick).pack(side="left")
        ttk.Button(sourcebar,text="Пример",command=self.example).pack(side="left",padx=5)
        ttk.Button(sourcebar,text="Новый текст",command=self.clear).pack(side="left")
        ttk.Label(left,textvariable=self.source_label,style="Meta.TLabel",wraplength=390).grid(row=2,column=0,sticky="w",pady=(0,6))
        editor=ttk.Frame(left,style="White.TFrame")
        editor.grid(row=3,column=0,sticky="nsew",pady=(0,10))
        self.entry=tk.Text(editor,wrap="word",height=7,width=38,undo=True,padx=12,pady=9,
                           foreground=INK_FG,background="#F9FBFF",insertbackground=NAVY,
                           relief="flat",highlightthickness=1,highlightbackground=BORDER,highlightcolor=BRAND,
                           font=("TkDefaultFont",11))
        ebar=ttk.Scrollbar(editor,orient="vertical",command=self.entry.yview)
        self.entry.configure(yscrollcommand=ebar.set)
        ebar.pack(side="right",fill="y")
        self.entry.pack(side="left",fill="both",expand=True)
        self.entry.bind("<<Modified>>", self.text_changed)
        self.lbl(left,"02   Оформление").grid(row=4,column=0,sticky="w",pady=(0,4))
        tabs=ttk.Notebook(left)
        tabs.grid(row=5,column=0,sticky="ew")
        look=ttk.Frame(tabs,padding=8,style="White.TFrame")
        doc=ttk.Frame(tabs,padding=8,style="White.TFrame")
        tabs.add(look,text="Почерк и бумага")
        tabs.add(doc,text="Документ и графики")
        for frame in (look,doc):
            frame.columnconfigure(0,weight=1)
            frame.columnconfigure(1,weight=1)
        self.combo(look,0,0,"Почерк",self.hand,HANDS)
        self.combo(look,0,1,"Чернила",self.ink,INKS)
        self.combo(look,2,0,"Лист",self.paper,PAPERS)
        self.combo(look,2,1,"Разлиновка",self.background,BACKGROUNDS)
        self.spin(look,4,0,"Размер почерка · пт",self.size,10,26,1)
        self.spin(look,4,1,"Неровность · от 0 до 1",self.variation,0,1,.05)
        self.lbl(doc,"Шапка первой страницы","Meta.TLabel").grid(row=0,column=0,columnspan=2,sticky="w")
        ttk.Entry(doc,textvariable=self.heading).grid(row=1,column=0,columnspan=2,sticky="ew",pady=(4,9))
        self.spin(doc,2,0,"Ширина графиков · мм",self.graph_size,45,175,5)
        ttk.Checkbutton(doc,text="Рисовать графики вектором",variable=self.vector).grid(row=3,column=1,sticky="w",padx=(4,0))
        self.lbl(doc,"Рисунки с осями переводятся в линии; фотографии остаются без изменений.","Meta.TLabel").grid(row=4,column=0,columnspan=2,sticky="w",pady=(5,4))
        ttk.Checkbutton(left,text="Автопредпросмотр при вводе текста",variable=self.auto).grid(row=6,column=0,sticky="w",pady=(7,0))
        left.grid_propagate(True)

        right.columnconfigure(0,weight=1)
        right.rowconfigure(2,weight=1)
        banner=ttk.Frame(right,style="White.TFrame")
        banner.grid(row=0,column=0,sticky="ew")
        self.lbl(banner,"03   Предпросмотр").pack(side="left")
        ttk.Label(banner,textvariable=self.banner,style="Badge.TLabel").pack(side="right",padx=3)
        toolbar=ttk.Frame(right,style="White.TFrame")
        toolbar.grid(row=1,column=0,sticky="ew",pady=(8,8))
        self.prev=ttk.Button(toolbar,text="‹",width=3,command=lambda:self.move(-1))
        self.prev.pack(side="left")
        ttk.Label(toolbar,textvariable=self.pages_label,style="Meta.TLabel",padding=(10,0)).pack(side="left")
        self.next=ttk.Button(toolbar,text="›",width=3,command=lambda:self.move(1))
        self.next.pack(side="left")
        zoom=ttk.Combobox(toolbar,textvariable=self.zoom,values=ZOOMS,state="readonly",width=13)
        zoom.pack(side="right")
        zoom.bind("<<ComboboxSelected>>",lambda _ : self.render_canvas())
        self.lbl(toolbar,"Масштаб","Meta.TLabel").pack(side="right",padx=7)
        viewport=ttk.Frame(right,style="White.TFrame")
        viewport.grid(row=2,column=0,sticky="nsew")
        viewport.rowconfigure(0,weight=1);viewport.columnconfigure(0,weight=1)
        self.canvas=tk.Canvas(viewport,bg=PAPER_AREA,highlightthickness=0,bd=0,width=1,height=1)
        self.canvas.grid(row=0,column=0,sticky="nsew")
        v=ttk.Scrollbar(viewport,orient="vertical",command=self.canvas.yview)
        h=ttk.Scrollbar(viewport,orient="horizontal",command=self.canvas.xview)
        v.grid(row=0,column=1,sticky="ns");h.grid(row=1,column=0,sticky="ew")
        self.canvas.configure(yscrollcommand=v.set,xscrollcommand=h.set)
        self.canvas.bind("<Configure>",self.resized)
        for tag in ("<MouseWheel>","<Button-4>","<Button-5>"):
            self.canvas.bind(tag,self.wheel)
        self.canvas.bind("<ButtonPress-1>",lambda e:self.canvas.scan_mark(e.x,e.y))
        self.canvas.bind("<B1-Motion>",lambda e:self.canvas.scan_dragto(e.x,e.y,gain=1))
        statline=ttk.Label(right,textvariable=self.stats,style="Meta.TLabel",wraplength=485)
        statline.grid(row=3,column=0,sticky="w",pady=(7,0))
        right.bind("<Configure>",lambda e:statline.configure(wraplength=max(200,e.width-28)),add="+")
        ttk.Label(layout,textvariable=self.status,style="Subtitle.TLabel").pack(anchor="w",fill="x",pady=(7,0))

    def combo(self, parent, row, col, label, var, mapping):
        self.lbl(parent,label,"Meta.TLabel").grid(row=row,column=col,sticky="w",padx=4)
        ttk.Combobox(parent,textvariable=var,values=list(mapping),state="readonly",width=17).grid(row=row+1,column=col,sticky="ew",padx=4,pady=(3,6))

    def spin(self, parent, row, col, label, var, low, high, step):
        self.lbl(parent,label,"Meta.TLabel").grid(row=row,column=col,sticky="w",padx=4)
        ttk.Spinbox(parent,textvariable=var,from_=low,to=high,increment=step,width=9).grid(row=row+1,column=col,sticky="w",padx=4,pady=(3,3))

    def replace_text(self, text):
        self.quiet_edits=True
        self.entry.configure(state="normal")
        self.entry.delete("1.0","end")
        if text:self.entry.insert("1.0",text)
        self.entry.edit_reset()
        self.entry.edit_modified(False)
        self.quiet_edits=False

    def clear(self):
        self.source=None
        self.source_label.set("Текст · редактируется в приложении")
        self.replace_text("")
        self.changed()
        self.entry.focus_set()

    def example(self):
        self.source=None
        self.source_label.set("Пример · можно редактировать")
        text=(ROOT/"examples"/"Пример.txt").read_text(encoding="utf-8-sig")
        self.replace_text(text)
        self.changed()
        self.build_preview()

    def open_source(self, path: Path):
        loc=Path(path).expanduser().resolve()
        if not loc.is_file() or loc.stat().st_size>48*1024*1024:
            raise ValueError("Выберите существующий DOCX или TXT не больше 48 МБ.")
        if loc.suffix.lower()==".txt":
            if loc.stat().st_size>1_500_000:
                raise ValueError("Текст слишком большой для поля редактирования.")
            text=loc.read_text(encoding="utf-8-sig")
            self.source=None
            self.source_label.set(f"Текст · {loc.name} · можно редактировать")
            self.replace_text(text)
        elif loc.suffix.lower()==".docx":
            self.source=loc
            self.source_label.set(f"Документ Word · {loc.name}")
            self.replace_text("Word открыт. Формулы, таблицы и рисунки сохраняются при экспорте.\n\n"
                              "Поля, почерк, разлиновка и масштаб графиков меняются ниже. Текст исходного DOCX редактируется в Word.")
            self.entry.configure(state="disabled")
        else:
            raise ValueError("Поддерживаются DOCX и TXT UTF-8.")
        self.changed()
        self.build_preview()

    def pick(self):
        n=filedialog.askopenfilename(parent=self.root,filetypes=[("Word и текст",("*.docx","*.txt")),("Все файлы","*")])
        if n:
            try:self.open_source(Path(n))
            except (OSError,ValueError) as ex:messagebox.showerror("Не удалось открыть",str(ex),parent=self.root)

    def text_changed(self, _=None):
        if self.entry.edit_modified():
            self.entry.edit_modified(False)
            if not self.quiet_edits and self.source is None:
                self.changed()

    def changed(self, *_):
        if self.quiet_edits or self.closed:return
        if self.auto_job is not None:
            self.root.after_cancel(self.auto_job)
            self.auto_job=None
        if self.auto.get() and self.source is None and self.entry.get("1.0","end-1c").strip():
            self.auto_job=self.root.after(720,self.auto_render)
        if self.proof:self.status.set("Есть изменения. Обновите предпросмотр перед сохранением.")
        self.sync()

    def auto_render(self):
        self.auto_job=None
        if self.active is None:self.build_preview(quiet=True)
        else:self.auto_job=self.root.after(400,self.auto_render)

    def snapshot(self):
        opt=Options(
            paper=PAPERS[self.paper.get()],background=BACKGROUNDS[self.background.get()],
            ink=INKS[self.ink.get()],size=float(self.size.get().replace(",",".")),
            graph_mm=float(self.graph_size.get().replace(",",".")),
            heading=self.heading.get(),variation=float(self.variation.get().replace(",",".")),
            style=HANDS[self.hand.get()],graphs="vector" if self.vector.get() else "keep")
        source=self.source
        text="" if source else self.entry.get("1.0","end-1c")
        if not source and not text.strip():raise ValueError("Введите текст или откройте Word.")
        return Snapshot(source,file_stamp(source) if source else None,text,opt)

    def current(self):
        try:return self.snapshot()
        except (ValueError,OSError,KeyError):return None

    def sync(self):
        if self.closed:return
        current=self.current()
        fresh=self.ready is not None and current==self.ready
        self.save_button.configure(state="normal" if self.active is None and current is not None else "disabled")
        self.refresh_button.configure(state="normal" if self.active is None and current is not None else "disabled")
        if self.active:self.banner.set("СТРОЮ PDF…")
        elif fresh:self.banner.set("АКТУАЛЬНО")
        elif self.doc is not None:self.banner.set("НУЖНО ОБНОВИТЬ")
        else:self.banner.set("ПРЕДПРОСМОТР")

    def build_preview(self, quiet=False):
        if self.active is not None or self.closed:return
        if self.auto_job is not None:
            self.root.after_cancel(self.auto_job)
            self.auto_job=None
        try:snap=self.snapshot()
        except Exception as ex:
            if not quiet:self.status.set(str(ex))
            self.sync()
            return
        if snap==self.ready and self.doc is not None:
            if self.picker_on_ready:
                self.picker_on_ready=False;self.choose_output()
            self.sync()
            return
        self.sequence+=1
        stem=f"proof-{self.sequence}"
        target=self.base/(stem+".pdf")
        self.active=snap
        self.status.set("Создаю PDF и обновляю предпросмотр…")
        self.sync()
        def worker():
            try:
                if snap.source:
                    if file_stamp(snap.source)!=snap.stamp:
                        raise ValueError("Исходный документ изменился. Обновите предпросмотр.")
                    stat=convert(snap.source,target,snap.options)
                    if file_stamp(snap.source)!=snap.stamp:
                        raise ValueError("Исходный документ изменился при экспорте. Повторите.")
                else:
                    textfile=self.base/(stem+".txt")
                    textfile.write_text(snap.text,encoding="utf-8")
                    try:stat=convert(textfile,target,snap.options)
                    finally:textfile.unlink(missing_ok=True)
                self.done.put((snap,target,stat,None))
            except Exception as ex:
                self.done.put((snap,target,None,str(ex)))
        Thread(target=worker,daemon=True,name="Перо · экспорт").start()

    def poll(self):
        if self.closed:return
        try:snap,target,stat,error=self.done.get_nowait()
        except Empty:
            self.root.after(85,self.poll)
            return
        self.active=None
        if self.close_after_render:
            self.finish_close();return
        if error is None:
            try:
                n=fitz.open(target)
                if len(n)<1:
                    n.close()
                    raise ValueError("В PDF не оказалось страниц.")
                former=self.proof
                if self.doc is not None:self.doc.close()
                self.doc=n;self.proof=target;self.ready=snap;self.report=stat
                self.index=min(self.index,len(n)-1)
                if former and former!=target:former.unlink(missing_ok=True)
                self.stats.set(f"{stat['pages']} стр.  ·  Формул {stat['equations']}  ·  Таблиц {stat['tables']}  ·  Векторных графиков {stat.get('vector_graphs',0)}  ·  Картинок {stat.get('raster_images',0)}")
                self.status.set("Предпросмотр готов." if self.current()==snap else "Параметры изменились. Обновите предпросмотр.")
                self.render_canvas()
            except Exception as ex:
                error=str(ex)
        if error:
            self.status.set(error)
            target.unlink(missing_ok=True)
        save_now=self.picker_on_ready and error is None and self.current()==snap
        self.picker_on_ready=False
        self.sync()
        if save_now:self.choose_output()
        if not self.closed:self.root.after(85,self.poll)

    def move(self, delta):
        if self.doc is None:return
        self.index=max(0,min(self.index+delta,len(self.doc)-1))
        self.render_canvas()

    def resized(self, _):
        if self.canvas_job is not None:self.root.after_cancel(self.canvas_job)
        self.canvas_job=self.root.after(95,self.render_canvas)

    def wheel(self,e):
        amount=0
        if e.num==4:amount=-3
        elif e.num==5:amount=3
        elif e.delta:amount=-3 if e.delta>0 else 3
        if amount:self.canvas.yview_scroll(amount,"units")

    def render_canvas(self):
        if self.closed:return
        self.canvas_job=None
        c=self.canvas
        cw=max(1,c.winfo_width());ch=max(1,c.winfo_height())
        if min(cw,ch)<28:return
        c.delete("all")
        if self.doc is None:
            self.pages_label.set("— / —")
            self.prev.configure(state="disabled");self.next.configure(state="disabled")
            c.configure(scrollregion=(0,0,cw,ch))
            c.create_text(cw/2,ch/2,text="Здесь появится лист PDF\n\nОткройте документ или нажмите «Пример» слева.",
                          width=max(150,cw-80),justify="center",fill=SECONDARY,font=("TkDefaultFont",12))
            return
        n=len(self.doc)
        self.pages_label.set(f"{self.index+1} / {n}")
        self.prev.configure(state="normal" if self.index>0 else "disabled")
        self.next.configure(state="normal" if self.index<n-1 else "disabled")
        pg=self.doc[self.index]
        zoom=self.zoom.get()
        if zoom=="Весь лист":scale=min((cw-46)/pg.rect.width,(ch-40)/pg.rect.height)
        elif zoom=="По ширине":scale=(cw-46)/pg.rect.width
        else:scale=float(zoom.rstrip("%"))/100*4/3
        scale=max(.12,min(scale,4))
        pix=pg.get_pixmap(matrix=fitz.Matrix(scale,scale),alpha=False)
        self.tk_image=tk.PhotoImage(data=base64.b64encode(pix.tobytes("png")).decode("ascii"))
        iw,ih=pix.width,pix.height
        x=max(20,(cw-iw)/2);y=max(17,(ch-ih)/2)
        c.create_rectangle(x+5,y+5,x+iw+6,y+ih+7,fill="#D2DAE9",outline="")
        c.create_image(x,y,image=self.tk_image,anchor="nw")
        c.configure(scrollregion=(0,0,max(cw,x+iw+22),max(ch,y+ih+23)),yscrollincrement=12,xscrollincrement=12)
        c.xview_moveto(0);c.yview_moveto(0)

    def save(self):
        if self.closed:return
        if self.current() is not None and self.current()==self.ready and self.proof:
            self.choose_output()
        elif self.active is None and self.current() is not None:
            self.picker_on_ready=True
            self.build_preview()
        elif self.current() is None:
            self.status.set("Сначала откройте документ или введите текст.")

    def choose_output(self):
        if not self.proof or self.ready is None or self.current()!=self.ready:return
        name=(self.source.stem if self.source else "Конспект")+" — рукописный.pdf"
        dest=filedialog.asksaveasfilename(parent=self.root,defaultextension=".pdf",initialfile=name,filetypes=[("Документ PDF","*.pdf")])
        if dest and self.current()==self.ready:
            try:
                copy_pdf(self.proof,Path(dest))
                self.status.set(f"Сохранено: {Path(dest).name}")
            except (OSError,ValueError) as ex:
                messagebox.showerror("Не удалось сохранить",str(ex),parent=self.root)

    def close(self):
        if self.active is not None:
            if messagebox.askyesno("Идёт экспорт","Дождаться завершения и закрыть окно?",parent=self.root):
                self.close_after_render=True
                self.status.set("Окно закроется после завершения экспорта.")
            return
        self.finish_close()

    def finish_close(self):
        self.closed=True
        if self.doc is not None:self.doc.close()
        self.workspace.cleanup()
        self.root.destroy()


if __name__=="__main__":
    root=tk.Tk()
    app=App(root,load_sample="--smoke" not in sys.argv)
    if "--smoke" in sys.argv:root.after(280,app.close)
    root.mainloop()
