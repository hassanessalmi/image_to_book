import re
import shutil
import subprocess
import tempfile
import threading
import time
import tkinter as tk

from pathlib import Path
from tkinter import ttk, filedialog, messagebox

from PIL import Image, ImageOps, ImageTk
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.section import WD_SECTION, WD_ORIENT


# =========================================================
# CONFIGURATION
# =========================================================

APP_NAME = "Image To Book"

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "Output"

# Dimensions A4 en centimètres
A4_SHORT = 21.0
A4_LONG = 29.7

# "etirer" : page entière, rien n'est coupé (légère déformation possible)
# "rogner" : page entière, sans déformation (les bords qui dépassent sont coupés)
MODE_PAGE = "etirer"

SUPPORTED_FORMATS = {
    ".jpg", ".jpeg", ".png",
    ".bmp", ".tiff", ".tif", ".webp"
}


# =========================================================
# TRI NATUREL DES FICHIERS
# =========================================================

def natural_sort(path):
    return [
        int(part) if part.isdecimal() else part.lower()
        for part in re.split(r"(\d+)", path.name)
    ]


# =========================================================
# RECHERCHE LIBREOFFICE
# =========================================================

def find_libreoffice():
    paths = [
        shutil.which("soffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    ]

    for path in paths:
        if path and Path(path).is_file():
            return path

    return None


# =========================================================
# IMAGE PLEINE PAGE
# =========================================================

def make_full_page(picture):
    """Ancre l'image au coin supérieur gauche de la page."""

    inline = picture._inline
    anchor = OxmlElement("wp:anchor")

    for key, value in {
        "distT": "0", "distB": "0", "distL": "0", "distR": "0",
        "simplePos": "0", "relativeHeight": "0", "behindDoc": "0",
        "locked": "0", "layoutInCell": "1", "allowOverlap": "1"
    }.items():
        anchor.set(key, value)

    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    anchor.append(simple)

    for tag, relative in (("wp:positionH", "page"), ("wp:positionV", "page")):
        position = OxmlElement(tag)
        position.set("relativeFrom", relative)
        offset = OxmlElement("wp:posOffset")
        offset.text = "0"
        position.append(offset)
        anchor.append(position)

    anchor.append(inline.find(qn("wp:extent")))
    anchor.append(OxmlElement("wp:wrapNone"))

    for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
        child = inline.find(qn(tag))
        if child is not None:
            anchor.append(child)

    inline.getparent().replace(inline, anchor)


# =========================================================
# CREATION DU DOCUMENT
# =========================================================

def create_book(images, output_docx, progress):
    document = Document()

    with tempfile.TemporaryDirectory(prefix="image_to_book_") as temp_folder:
        normalized_dir = Path(temp_folder)

        for index, image_path in enumerate(images):

            # Une section par page
            if index == 0:
                section = document.sections[0]
            else:
                section = document.add_section(WD_SECTION.NEW_PAGE)

            # Lire et normaliser l'image
            with Image.open(image_path) as original:
                image = ImageOps.exif_transpose(original)
                width, height = image.size

                # Transparence : poser l'image sur un fond blanc
                if image.mode in ("RGBA", "LA", "PA") or "transparency" in image.info:
                    image = image.convert("RGBA")
                    background = Image.new("RGBA", image.size, "white")
                    image = Image.alpha_composite(background, image)

                image = image.convert("RGB")

                # Rogner au format A4 si demandé
                if MODE_PAGE == "rogner":
                    target = A4_LONG / A4_SHORT
                    if width <= height:
                        target = 1 / target
                    size = (
                        min(width, round(height * target)),
                        min(height, round(width / target))
                    )
                    image = ImageOps.fit(image, size)

                normalized_path = normalized_dir / f"page_{index + 1:05d}.png"
                image.save(normalized_path, format="PNG")

            # Orientation et taille de la page
            if width > height:
                section.orientation = WD_ORIENT.LANDSCAPE
                page_width, page_height = A4_LONG, A4_SHORT
            else:
                section.orientation = WD_ORIENT.PORTRAIT
                page_width, page_height = A4_SHORT, A4_LONG

            section.page_width = Cm(page_width)
            section.page_height = Cm(page_height)

            # Marges nulles
            section.top_margin = Cm(0)
            section.bottom_margin = Cm(0)
            section.left_margin = Cm(0)
            section.right_margin = Cm(0)
            section.header_distance = Cm(0)
            section.footer_distance = Cm(0)

            # L'image prend exactement la taille de la page
            paragraph = document.add_paragraph()

            picture = paragraph.add_run().add_picture(
                str(normalized_path),
                width=Cm(page_width),
                height=Cm(page_height)
            )

            make_full_page(picture)

            # add_section() crée un paragraphe vide qui peut déborder sur
            # une page blanche : on déplace le saut de section sur le
            # paragraphe de l'image précédente
            if index > 0:
                previous, empty = document.paragraphs[-3:-1]
                sect_pr = empty._p.pPr.sectPr
                previous._p.get_or_add_pPr()._insert_sectPr(sect_pr)
                empty._p.getparent().remove(empty._p)

            progress(index + 1, len(images), image_path.name)

        document.save(output_docx)


# =========================================================
# CONVERSION ODT ET PDF
# =========================================================

def convert_document(soffice, docx_path, output_folder):
    with tempfile.TemporaryDirectory() as profile:
        profile_uri = Path(profile).resolve().as_uri()

        for fmt in ["odt", "pdf"]:
            command = [
                soffice,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--convert-to", fmt,
                "--outdir", str(output_folder),
                str(docx_path)
            ]

            result = subprocess.run(
                command,
                capture_output=True,
                text=True,
                errors="replace",
                timeout=900
            )

            expected = output_folder / f"{docx_path.stem}.{fmt}"

            if result.returncode != 0 or not expected.exists():
                raise RuntimeError(
                    f"Erreur de conversion {fmt.upper()} :\n"
                    f"{result.stderr}\n{result.stdout}"
                )

    return (
        output_folder / f"{docx_path.stem}.odt",
        output_folder / f"{docx_path.stem}.pdf"
    )


# =========================================================
# APPLICATION PRINCIPALE
# =========================================================

class ImageToBook:

    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)

        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        window_width = int(screen_width * 0.95)
        window_height = int(screen_height * 0.90)
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 4

        root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        root.minsize(800, 550)

        self.folder = tk.StringVar()
        self.images = []
        self.preview_image = None
        self.is_generating = False

        self.create_interface()

    # ------------------------- INTERFACE -------------------------

    def create_interface(self):
        main = ttk.Frame(self.root, padding=15)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)

        header = ttk.Frame(main)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(header, text="IMAGE TO BOOK",
                  font=("Segoe UI", 25, "bold")).pack(anchor="w")
        ttk.Label(header, text="Transformez vos images en livre numérique",
                  font=("Segoe UI", 11)).pack(anchor="w", pady=3)

        source = ttk.LabelFrame(main, text="1. Dossier source", padding=10)
        source.grid(row=1, column=0, sticky="ew", pady=5)
        path_frame = ttk.Frame(source)
        path_frame.pack(fill="x")
        ttk.Entry(path_frame, textvariable=self.folder,
                  font=("Segoe UI", 10)).pack(
            side="left", fill="x", expand=True, ipady=6)
        ttk.Button(path_frame, text="Parcourir...",
                   command=self.browse_folder).pack(side="left", padx=8)
        ttk.Button(source, text="Analyser les images",
                   command=self.scan_images).pack(anchor="w", pady=(8, 0))

        # La barre du bas est placée avant la zone centrale pour rester visible
        bottom = ttk.Frame(main)
        bottom.grid(row=5, column=0, sticky="ew", pady=(10, 0))
        ttk.Separator(bottom).pack(fill="x", pady=(0, 10))
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(fill="x", pady=4)
        self.status = ttk.Label(bottom, text="En attente...")
        self.status.pack(anchor="w", pady=5)

        self.generate_button = tk.Button(
            bottom, text="📘  CRÉER MON LIVRE ODT + PDF",
            command=self.generate, font=("Segoe UI", 13, "bold"),
            bg="#1769AA", fg="white", activebackground="#0D477A",
            activeforeground="white", disabledforeground="#DDDDDD",
            relief="flat", bd=0, cursor="hand2", pady=13, state="disabled")
        self.generate_button.pack(fill="x", pady=(8, 2))
        self.generate_button.bind("<Enter>", self.button_hover)
        self.generate_button.bind("<Leave>", self.button_leave)

        content = ttk.Frame(main)
        content.grid(row=2, column=0, sticky="nsew", pady=10)
        content.columnconfigure(0, weight=1, uniform="half")
        content.columnconfigure(1, weight=1, uniform="half")
        content.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(content, text="2. Pages détectées", padding=10)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self.count_label = ttk.Label(left, text="0 image(s) détectée(s)")
        self.count_label.pack(anchor="w", pady=5)
        list_frame = ttk.Frame(left)
        list_frame.pack(fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        scrollbar.pack(side="right", fill="y")
        self.image_list = tk.Listbox(
            list_frame, font=("Segoe UI", 10), height=5,
            yscrollcommand=scrollbar.set, selectmode=tk.SINGLE,
            activestyle="dotbox")
        self.image_list.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.image_list.yview)
        self.image_list.bind("<<ListboxSelect>>", self.show_preview)

        right = ttk.LabelFrame(content, text="3. Prévisualisation", padding=10)
        right.grid(row=0, column=1, sticky="nsew")
        self.preview_info = ttk.Label(right, text="Aucune page sélectionnée")
        self.preview_info.pack(side="bottom", pady=8)
        # Cadre de taille fixe : l'image ne peut pas agrandir la fenêtre
        self.preview_box = ttk.Frame(right, width=200, height=150)
        self.preview_box.pack(fill="both", expand=True)
        self.preview_box.pack_propagate(False)
        self.preview_label = ttk.Label(
            self.preview_box, text="Sélectionnez une image", anchor="center")
        self.preview_label.pack(fill="both", expand=True)

        output = ttk.LabelFrame(main, text="4. Destination", padding=8)
        output.grid(row=3, column=0, sticky="ew", pady=5)
        ttk.Label(output, text=str(OUTPUT_DIR),
                  foreground="#2878C8").pack(anchor="w")

        settings = ttk.Frame(main)
        settings.grid(row=4, column=0, sticky="ew", pady=5)
        for setting in ["Format : A4", "Orientation : Automatique",
                        "Placement : Pleine page", "Export : ODT + PDF"]:
            ttk.Label(settings, text=setting).pack(side="left", padx=8)

    def button_hover(self, event):
        if not self.is_generating and self.images:
            self.generate_button.config(bg="#0D477A")

    def button_leave(self, event):
        if not self.is_generating:
            self.generate_button.config(bg="#1769AA")

    # ------------------------- DOSSIER -------------------------

    def browse_folder(self):
        if self.is_generating:
            return

        folder = filedialog.askdirectory(
            title="Sélectionner le dossier contenant les pages du livre")

        if folder:
            self.folder.set(folder)
            self.scan_images()

    def scan_images(self):
        if self.is_generating:
            return

        text = self.folder.get().strip().strip('"')

        # Un champ vide ne doit pas désigner le dossier courant
        if not text or not Path(text).is_dir():
            messagebox.showerror(
                "Dossier invalide",
                "Veuillez sélectionner un dossier valide.")
            return

        try:
            self.images = sorted(
                [p for p in Path(text).iterdir()
                 if p.is_file() and p.suffix.lower() in SUPPORTED_FORMATS],
                key=natural_sort)
        except OSError as error:
            messagebox.showerror("Dossier illisible", str(error))
            return

        self.image_list.delete(0, tk.END)

        for index, image in enumerate(self.images):
            self.image_list.insert(
                tk.END, f"Page {index + 1:03d} - {image.name}")

        count = len(self.images)
        self.count_label.config(text=f"{count} image(s) détectée(s)")
        self.preview_label.config(image="", text="Sélectionnez une image")
        self.preview_info.config(text="Aucune page sélectionnée")
        self.preview_image = None
        self.status.config(text=f"Analyse terminée : {count} image(s).")

        if count:
            self.image_list.selection_set(0)
            self.generate_button.config(state="normal", bg="#1769AA")
            self.show_preview()
        else:
            self.generate_button.config(state="disabled")
            messagebox.showwarning(
                "Aucune image",
                "Aucune image compatible trouvée dans ce dossier.")

    # ------------------------- APERCU -------------------------

    def show_preview(self, event=None):
        selection = self.image_list.curselection()

        if not selection:
            return

        index = selection[0]

        try:
            with Image.open(self.images[index]) as original:
                image = ImageOps.exif_transpose(original)
                width, height = image.size

                self.root.update_idletasks()
                image.thumbnail(
                    (max(self.preview_box.winfo_width(), 200),
                     max(self.preview_box.winfo_height(), 150)),
                    Image.Resampling.LANCZOS)

                self.preview_image = ImageTk.PhotoImage(image.convert("RGB"))

            self.preview_label.config(image=self.preview_image, text="")
            orientation = "Paysage" if width > height else "Portrait"
            self.preview_info.config(
                text=f"Page {index + 1} | {width} × {height} px | {orientation}")

        except Exception as error:
            self.preview_label.config(
                image="", text="Impossible de lire cette image")
            self.preview_info.config(text=str(error))

    # ------------------------- GENERATION -------------------------

    def generate(self):
        if self.is_generating or not self.images:
            return

        self.is_generating = True
        self.generate_button.config(
            state="disabled", bg="#777777", text="GÉNÉRATION EN COURS...")
        self.progress["value"] = 0
        self.progress["maximum"] = len(self.images)

        threading.Thread(
            target=self.worker, args=(list(self.images),), daemon=True
        ).start()

    def update_progress(self, current, total, filename):
        def update():
            self.progress["value"] = current
            self.status.config(
                text=f"Création page {current}/{total} : {filename}")

        self.root.after(0, update)

    def worker(self, images):
        try:
            soffice = find_libreoffice()

            if not soffice:
                raise RuntimeError(
                    "LibreOffice introuvable.\n"
                    "Installez LibreOffice puis relancez l'application.")

            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

            # Nom daté : les anciens livres ne sont pas écrasés
            name = time.strftime("Livre_%Y-%m-%d_%H-%M-%S")

            # Dossier temporaire : un ancien fichier ne peut pas
            # faire croire à une conversion réussie
            with tempfile.TemporaryDirectory() as work:
                work = Path(work)
                docx_path = work / f"{name}.docx"

                create_book(images, docx_path, self.update_progress)

                self.root.after(0, lambda: self.status.config(
                    text="Conversion en ODT et PDF..."))

                odt, pdf = [
                    Path(shutil.move(str(f), str(OUTPUT_DIR / f.name)))
                    for f in convert_document(soffice, docx_path, work)
                ]

            self.root.after(0, lambda: self.finished(odt, pdf))

        except Exception as error:
            message = str(error)
            self.root.after(0, lambda: self.failed(message))

    def reset_button(self):
        self.is_generating = False
        self.generate_button.config(
            state="normal" if self.images else "disabled",
            bg="#1769AA", text="📘  CRÉER MON LIVRE ODT + PDF")

    def finished(self, odt, pdf):
        self.reset_button()
        self.status.config(text="Livre créé avec succès !")
        messagebox.showinfo(
            "Création terminée",
            f"Votre livre est prêt !\n\nODT : {odt}\n\nPDF : {pdf}")

    def failed(self, error):
        self.reset_button()
        self.status.config(text="Erreur de génération.")
        messagebox.showerror("Erreur", error)


# =========================================================
# DEMARRAGE
# =========================================================

if __name__ == "__main__":
    root = tk.Tk()

    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass

    app = ImageToBook(root)
    root.mainloop()