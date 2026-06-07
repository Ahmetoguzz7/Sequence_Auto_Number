import os
import re
import getpass
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime
import webbrowser
import win32com.client

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# ======================== CANLI RENK PALETİ ========================
BG_DARK = "#0a0f1a"
BG_CARD = "#1a1f2e"
BG_SIDEBAR = "#05080f"
FG_PRIMARY = "#ff6b6b"
FG_AGS = "#51cf66"
FG_MEOS = "#ff922b"
FG_NEON = "#5f3dc4"
FG_PINK = "#f06595"
FG_CYAN = "#3bc9db"
TEXT_WHITE = "#f8f9fa"
TEXT_GRAY = "#adb5bd"


class AGS_MEOS_V2_2:
    def __init__(self, root):
        self.root = root
        self.root.title(
            "AGS & MEOS TestStand Numaralandırma v2.2 (Hiyerarşik Motor)")

        self.root.state('zoomed')
        self.root.configure(bg=BG_DARK)
        self.root.resizable(True, True)
        self.root.minsize(1024, 650)

        try:
            if os.path.exists("ni_logo.ico"):
                self.root.iconbitmap("ni_logo.ico")
        except:
            pass

        # --- TESTSTAND 32-BIT API MOTORU ---
        # 32-bit Python + 32-bit TestStand kombinasyonu gerektirir.
        # EXE'yi 32-bit Python ile derlediğinizden emin olun.
        self.engine = None
        last_err = None
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except:
            pass
        for com_id in ["TestStand.Engine.1", "TestStand32.Engine.1"]:
            try:
                self.engine = win32com.client.Dispatch(com_id)
                break
            except Exception as e:
                last_err = e

        if self.engine is None:
            messagebox.showerror(
                "HATA",
                f"NI TestStand Engine (32-bit) bulunamadı!\n\n"
                f"Kontrol listesi:\n"
                f"  • NI TestStand kurulu ve lisanslı mı?\n"
                f"  • Bu EXE 32-bit Python ile derlendi mi?\n"
                f"  • TestStand ile Python bitliği eşleşiyor mu?\n\n"
                f"Hata: {last_err}"
            )
            return

        self.beyes_logo_path = "C:\\Users\\oguzm\\Desktop\\TestStant\\beyes_logo.png"
        self.aselsan_logo_path = "C:\\Users\\oguzm\\Desktop\\TestStant\\aselsan-png-logo.png"
        self.ni_logo_path = "C:\\Users\\oguzm\\Desktop\\TestStant\\ni_logo.png"

        self.windows_user = getpass.getuser()
        self.display_name = self.windows_user.capitalize()

        self.desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        self.notes_file = os.path.join(
            self.desktop, "AGS_uygulama_notları.txt")

        self.app_data_dir = os.path.join(
            os.path.expanduser("~"), "AppData", "Local", "AGS_MEOS")
        if not os.path.exists(self.app_data_dir):
            try:
                os.makedirs(self.app_data_dir)
            except:
                pass
        self.tutorial_flag = os.path.join(
            self.app_data_dir, "tutorial_seen.flag")

        self.selected_mode = "AGS"
        self.setup_ui()

        if not os.path.exists(self.tutorial_flag):
            self.root.after(500, self.show_tutorial)

    # =========================================================================
    # TUTORIAL
    # =========================================================================
    def show_tutorial(self):
        tuto = tk.Toplevel(self.root)
        tuto.title("Hızlı Başlangıç Rehberi")
        tuto.geometry("700x450")
        tuto.configure(bg=BG_CARD)
        tuto.resizable(False, False)
        tuto.transient(self.root)
        tuto.grab_set()

        slides = [
            {
                "title": "🚀 Sisteme Hoş Geldiniz!",
                "text": "Bu araç, TestStand Sequence dosyalarınızı otomatik olarak\nnumaralandırmak için geliştirilmiştir.\n\nOrijinal dosyanız asla bozulmaz, işlemler %100 güvenlidir.",
                "color": FG_CYAN
            },
            {
                "title": "🎯 Hiyerarşik Numaralandırma",
                "text": "Level 1 (MainSequence): 02000000, 03000000\n"
                        "Level 2 (Sequence Call içi): 02010000, 02020000\n"
                        "Level 3 (Daha derin): 02030100, 02030200\n"
                        "Level 4 (En derin): 02030501, 02030502\n\n"
                        "Her seviye, üst seviyenin ID'sine gömülerek artar.",
                "color": FG_MEOS
            },
            {
                "title": "📁 İşlem ve Kayıt",
                "text": "Sadece 'Result Recording: Enabled' olan adımlar numaralandırılır.\n"
                        "Sequence isimleri de otomatik olarak güncellenir.\n\n"
                        "Sonuç anında Masaüstünüze yeni bir dosya olarak kaydedilir.",
                "color": FG_AGS
            }
        ]

        self.current_slide = 0

        lbl_title = tk.Label(tuto, text="", font=(
            "Segoe UI", 22, "bold"), bg=BG_CARD)
        lbl_title.pack(pady=(50, 20))

        lbl_text = tk.Label(tuto, text="", font=(
            "Segoe UI", 12), fg=TEXT_WHITE, bg=BG_CARD, justify=tk.CENTER)
        lbl_text.pack(pady=20)

        def update_slide():
            slide = slides[self.current_slide]
            lbl_title.config(text=slide["title"], fg=slide["color"])
            lbl_text.config(text=slide["text"])
            if self.current_slide == len(slides) - 1:
                btn_next.config(text="Anladım, Başla ✅", bg=FG_AGS, fg=BG_DARK)
            else:
                btn_next.config(text="Sonraki ➔", bg=FG_NEON, fg="white")

        def next_slide():
            if self.current_slide < len(slides) - 1:
                self.current_slide += 1
                update_slide()
            else:
                try:
                    with open(self.tutorial_flag, "w") as f:
                        f.write("seen")
                except:
                    pass
                tuto.destroy()

        btn_next = tk.Button(tuto, text="Sonraki ➔", command=next_slide, bg=FG_NEON, fg="white",
                             font=("Segoe UI", 12, "bold"), relief=tk.FLAT, padx=40, pady=10, cursor="hand2")
        btn_next.pack(side=tk.BOTTOM, pady=50)

        update_slide()

    # =========================================================================
    # UI KURULUM
    # =========================================================================
    def setup_ui(self):
        main_container = tk.Frame(self.root, bg=BG_DARK)
        main_container.pack(fill=tk.BOTH, expand=True)

        # ---------------- SOL PANEL ----------------
        sidebar = tk.Frame(main_container, bg=BG_SIDEBAR, width=320)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        logo_frame = tk.Frame(sidebar, bg=BG_SIDEBAR, height=100)
        logo_frame.pack(fill=tk.X, pady=(25, 15))

        if PIL_AVAILABLE:
            self.add_logo(logo_frame, self.beyes_logo_path, "BEYES")
            self.add_logo(logo_frame, self.aselsan_logo_path, "ASELSAN")
            self.add_logo(logo_frame, self.ni_logo_path, "NI")
        else:
            tk.Label(logo_frame, text="BEYES | ASELSAN | NI", fg=FG_NEON,
                     bg=BG_SIDEBAR, font=("Segoe UI", 14, "bold")).pack(expand=True)

        tk.Label(sidebar, text="━" * 40, fg=FG_PINK,
                 bg=BG_SIDEBAR).pack(pady=5)
        tk.Label(sidebar, text=f"👤 {self.display_name}", font=(
            "Segoe UI", 14, "bold"), fg=FG_CYAN, bg=BG_SIDEBAR).pack()

        contact_frame = tk.Frame(sidebar, bg=BG_CARD, relief=tk.FLAT,
                                 bd=1, highlightbackground=FG_NEON, highlightthickness=1)
        contact_frame.pack(fill=tk.X, padx=15, pady=(20, 10))

        tk.Label(contact_frame, text="📞 İLETİŞİM", font=(
            "Segoe UI", 10, "bold"), fg=FG_PRIMARY, bg=BG_CARD).pack(pady=(8, 10))

        linkedin_frame = tk.Frame(contact_frame, bg=BG_CARD)
        linkedin_frame.pack(pady=3)
        tk.Label(linkedin_frame, text="🔗 ", font=("Segoe UI", 10),
                 fg=FG_NEON, bg=BG_CARD).pack(side=tk.LEFT)
        lnk = tk.Label(linkedin_frame, text="Ahmet Oğuz Mertoğlu", font=(
            "Segoe UI", 9, "underline"), fg=FG_CYAN, bg=BG_CARD, cursor="hand2")
        lnk.pack(side=tk.LEFT)
        lnk.bind("<Button-1>", lambda e: webbrowser.open(
            "https://www.linkedin.com/in/ahmet-o%C4%9Fuz-merto%C4%9Flu-274aa9224/"))

        mail_frame = tk.Frame(contact_frame, bg=BG_CARD)
        mail_frame.pack(pady=3)
        tk.Label(mail_frame, text="📧 ", font=("Segoe UI", 10),
                 fg=FG_NEON, bg=BG_CARD).pack(side=tk.LEFT)
        eml = tk.Label(mail_frame, text="oguzmertoglu7@gmail.com",
                       font=("Segoe UI", 9, "underline"), fg=FG_CYAN, bg=BG_CARD, cursor="hand2")
        eml.pack(side=tk.LEFT)
        eml.bind("<Button-1>",
                 lambda e: webbrowser.open("mailto:oguzmertoglu7@gmail.com"))

        tk.Frame(contact_frame, height=2, bg=FG_NEON).pack(
            fill=tk.X, pady=(15, 0))

        tk.Label(sidebar, text="📝 NOT DEFTERİM", font=("Segoe UI", 12,
                 "bold"), fg=FG_PINK, bg=BG_SIDEBAR).pack(pady=(15, 5))

        self.notes_text = tk.Text(sidebar, height=15, width=35, bg="#0d1117", fg=TEXT_WHITE,
                                  insertbackground=FG_CYAN, relief=tk.FLAT, font=("Consolas", 10))
        self.notes_text.pack(padx=15, pady=5, fill=tk.BOTH, expand=True)
        self.load_notes()

        btn_frame = tk.Frame(sidebar, bg=BG_SIDEBAR)
        btn_frame.pack(pady=10)
        tk.Button(btn_frame, text="💾 Kaydet", command=self.save_notes, bg=FG_AGS, fg=BG_DARK, font=(
            "Segoe UI", 10, "bold"), relief=tk.FLAT, padx=15, cursor="hand2").pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="ℹ️ Hakkında", command=self.show_about, bg=FG_PRIMARY, fg="white", font=(
            "Segoe UI", 10, "bold"), relief=tk.FLAT, padx=15, cursor="hand2").pack(side=tk.LEFT, padx=5)

        # ---------------- SAĞ PANEL ----------------
        right_panel = tk.Frame(main_container, bg=BG_DARK)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH,
                         expand=True, padx=50, pady=30)

        title_frame = tk.Frame(right_panel, bg=BG_DARK)
        title_frame.pack(fill=tk.X, pady=(0, 20))

        tk.Label(title_frame, text="🚀 AGS & MEOS NUMARALANDIRMA", font=(
            "Segoe UI", 28, "bold"), fg=FG_PRIMARY, bg=BG_DARK).pack()
        tk.Label(title_frame, text="Hiyerarşik TestStand API motoru — her level kendi üstüne gömülü.", font=(
            "Segoe UI", 12, "italic"), fg=TEXT_GRAY, bg=BG_DARK).pack(pady=(5, 0))

        selection_frame = tk.Frame(right_panel, bg=BG_DARK)
        selection_frame.pack(fill=tk.X, pady=15)

        selection_frame.columnconfigure(0, weight=1, uniform="group")
        selection_frame.columnconfigure(1, weight=1, uniform="group")

        mode_card = tk.Frame(selection_frame, bg=BG_CARD, relief=tk.FLAT,
                             bd=2, highlightbackground=FG_NEON, highlightthickness=1)
        mode_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        tk.Label(mode_card, text="🎯 ÇALIŞMA MODU", font=(
            "Segoe UI", 12, "bold"), fg=FG_PINK, bg=BG_CARD).pack(pady=(15, 10))

        mode_btn_frame = tk.Frame(mode_card, bg=BG_CARD)
        mode_btn_frame.pack(pady=(0, 15))

        self.ags_btn = tk.Button(mode_btn_frame, text="🔵 AGS (Sabit 8)", command=lambda: self.set_mode("AGS"),
                                 bg=FG_AGS, fg=BG_DARK, font=("Segoe UI", 11, "bold"), relief=tk.FLAT, padx=15, pady=5, cursor="hand2")
        self.ags_btn.pack(side=tk.LEFT, padx=5)

        self.meos_btn = tk.Button(mode_btn_frame, text="🟠 MEOS (Esnek)", command=lambda: self.set_mode("MEOS"),
                                  bg=BG_CARD, fg=FG_MEOS, font=("Segoe UI", 11, "bold"), relief=tk.FLAT, padx=15, pady=5, cursor="hand2")
        self.meos_btn.pack(side=tk.LEFT, padx=5)

        digit_card = tk.Frame(selection_frame, bg=BG_CARD, relief=tk.FLAT,
                              bd=2, highlightbackground=FG_NEON, highlightthickness=1)
        digit_card.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        tk.Label(digit_card, text="⚙️ HANE SAYISI", font=(
            "Segoe UI", 12, "bold"), fg=FG_PINK, bg=BG_CARD).pack(pady=(15, 10))

        self.digit_var = tk.IntVar(value=8)
        self.spinbox = ttk.Spinbox(digit_card, from_=6, to=12, increment=2, textvariable=self.digit_var,
                                   state="disabled", width=8, font=("Segoe UI", 14, "bold"), justify="center")
        self.spinbox.pack(pady=(0, 15))

        self.process_btn = tk.Button(right_panel, text="📁 DOSYAYI SEÇ VE İŞLE", command=self.process_file,
                                     bg=FG_AGS, fg=BG_DARK, font=("Segoe UI", 16, "bold"), padx=40, pady=15, relief=tk.FLAT, cursor="hand2")
        self.process_btn.pack(pady=20)

        info_frame = tk.Frame(right_panel, bg=BG_CARD, relief=tk.FLAT,
                              bd=2, highlightbackground=FG_NEON, highlightthickness=2)
        info_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 20))

        tk.Label(info_frame, text="📌 HİYERARŞİK NUMARALANDIRMA KURALLARI", font=(
            "Segoe UI", 12, "bold"), fg=FG_CYAN, bg=BG_CARD).pack(pady=(15, 5))

        scroll_frame = tk.Frame(info_frame, bg=BG_CARD)
        scroll_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=(5, 15))

        scrollbar = ttk.Scrollbar(scroll_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.info_text_widget = tk.Text(scroll_frame, font=("Segoe UI", 11), fg=TEXT_WHITE, bg=BG_CARD,
                                        yscrollcommand=scrollbar.set, relief=tk.FLAT, wrap=tk.WORD, height=6)
        self.info_text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.info_text_widget.yview)

        info_text = (
            "• Level 1 — MainSequence adımları: 02000000, 03000000 ... (her 2 hanede bir blok artar)\n\n"
            "• Level 2 — Bir Sequence Call'un içi: 02010000, 02020000 ... (3. blok artar)\n\n"
            "• Level 3 — Level 2'nin içindeki Sequence Call: 02030100, 02030200 ... (4. blok artar)\n\n"
            "• Level 4 — Level 3'ün içindeki Sequence Call: 02030501, 02030502 ... (5. blok artar)\n\n"
            "• Sadece 'Result Recording: Enabled' olan adımlar numaralandırılır.\n\n"
            "• Sequence isimleri, içindeki numaraya göre otomatik güncellenir.\n\n"
            "• Orijinal dosyanıza asla dokunulmaz, yeni dosya Masaüstüne kaydedilir."
        )
        self.info_text_widget.insert(tk.END, info_text)
        self.info_text_widget.config(state="disabled")

    # =========================================================================
    # YARDIMCI FONKSİYONLAR
    # =========================================================================
    def add_logo(self, parent, path, alt_text):
        try:
            if os.path.exists(path):
                img = Image.open(path)
                img = img.resize((70, 50), Image.Resampling.LANCZOS)
                photo = ImageTk.PhotoImage(img)
                lbl = tk.Label(parent, image=photo, bg=BG_SIDEBAR)
                lbl.image = photo
                lbl.pack(side=tk.LEFT, expand=True)
            else:
                tk.Label(parent, text=alt_text, fg=FG_NEON, bg=BG_SIDEBAR, font=(
                    "Segoe UI", 10, "bold")).pack(side=tk.LEFT, expand=True)
        except:
            tk.Label(parent, text=alt_text, fg=FG_NEON, bg=BG_SIDEBAR, font=(
                "Segoe UI", 10, "bold")).pack(side=tk.LEFT, expand=True)

    def set_mode(self, mode):
        self.selected_mode = mode
        if mode == "AGS":
            self.ags_btn.config(bg=FG_AGS, fg=BG_DARK)
            self.meos_btn.config(bg=BG_CARD, fg=FG_MEOS)
            self.digit_var.set(8)
            self.spinbox.config(state="disabled")
            self.process_btn.config(bg=FG_AGS)
        else:
            self.ags_btn.config(bg=BG_CARD, fg=FG_PRIMARY)
            self.meos_btn.config(bg=FG_MEOS, fg=BG_DARK)
            self.spinbox.config(state="readonly")
            self.process_btn.config(bg=FG_MEOS)

    def load_notes(self):
        try:
            if os.path.exists(self.notes_file):
                with open(self.notes_file, "r", encoding="utf-8") as f:
                    self.notes_text.insert(tk.END, f.read())
        except:
            pass

    def save_notes(self):
        try:
            with open(self.notes_file, "w", encoding="utf-8") as f:
                f.write(self.notes_text.get("1.0", tk.END).strip())
            messagebox.showinfo("✅ Başarılı", "Notlar Masaüstüne kaydedildi!")
        except Exception as e:
            messagebox.showerror("❌ Hata", f"Notlar kaydedilemedi:\n{e}")

    def show_about(self):
        abt = tk.Toplevel(self.root)
        abt.title("Hakkında")
        abt.geometry("600x500")
        abt.configure(bg=BG_CARD)
        abt.resizable(False, False)
        abt.transient(self.root)
        abt.grab_set()

        tk.Label(abt, text="✨ AGS & MEOS TestStand Arayüzü ✨", font=(
            "Segoe UI", 16, "bold"), fg=FG_PRIMARY, bg=BG_CARD).pack(pady=(30, 10))
        tk.Label(abt, text="TestStand Sequence Numaralandırma Arayüzü",
                 font=("Segoe UI", 11), fg=TEXT_GRAY, bg=BG_CARD).pack()

        tk.Frame(abt, height=2, bg=FG_NEON).pack(fill=tk.X, padx=50, pady=20)

        dev_frame = tk.Frame(abt, bg=BG_CARD)
        dev_frame.pack(pady=10)
        tk.Label(dev_frame, text="👨‍💻 Geliştirici: ", font=(
            "Segoe UI", 12, "bold"), fg=TEXT_WHITE, bg=BG_CARD).pack(side=tk.LEFT)
        lnk = tk.Label(dev_frame, text="Ahmet Oğuz Mertoğlu", font=(
            "Segoe UI", 12, "underline"), fg=FG_CYAN, bg=BG_CARD, cursor="hand2")
        lnk.pack(side=tk.LEFT)
        lnk.bind("<Button-1>", lambda e: webbrowser.open(
            "https://www.linkedin.com/in/ahmet-o%C4%9Fuz-merto%C4%9Flu-274aa9224/"))

        tk.Label(abt, text="⚡ Test Sistemleri Mühendisi", font=(
            "Segoe UI", 11, "italic"), fg=FG_MEOS, bg=BG_CARD).pack(pady=5)

        tk.Frame(abt, height=1, bg=TEXT_GRAY).pack(
            fill=tk.X, padx=100, pady=10)

        tk.Label(abt, text="Versiyon: v2.2", font=("Segoe UI", 10),
                 fg=TEXT_GRAY, bg=BG_CARD).pack(pady=5)
        tk.Label(abt, text="© 2024 - Tüm hakları saklıdır.",
                 font=("Segoe UI", 9), fg=TEXT_GRAY, bg=BG_CARD).pack()

        tk.Button(abt, text="Kapat", command=abt.destroy, bg=FG_AGS, fg=BG_DARK, font=(
            "Segoe UI", 11, "bold"), relief=tk.FLAT, padx=30, pady=8, cursor="hand2").pack(pady=25)

    # =========================================================================
    # YENİ HIYERARŞİK NUMARALANDIRMA MOTORU
    # =========================================================================

    # Kaplama bloğu olarak işaretlenecek anahtar kelimeler
    KAPLAMA_KEYWORDS = [
        "kaplama öncesi test",
        "kaplama sonrasi test",
        "kaplama sonrası test",
        "kaplama oncesi test",
        "kaplama öncesi",
        "kaplama sonrası",
        "kaplama oncesi",
        "kaplama sonrasi",
        "kaplama",
    ]

    def clean_name(self, name):
        """Adım adından eski numarayı siler, saf ismi döndürür."""
        name = name.strip()
        # [02030100] veya [02030100 ] gibi köşeli parantez içindeki numaraları sil
        name = re.sub(r'^\[\s*\d+\s*\]\s*', '', name)
        # 100000. veya 020300. gibi başta gelen 3+ haneli sayı + nokta/boşluk
        name = re.sub(r'^\d{3,}[\.\s]+', '', name)
        # 25. veya 3. gibi başta gelen kısa sıralama numarası + nokta + boşluk
        name = re.sub(r'^\d{1,2}\.\s+', '', name)
        return name.strip()

    def is_kaplama_block(self, step_clean_name, called_seq_raw=None, step=None):
        """
        2 Katmanlı Kaplama Kontrolü:

        Katman 1 — Adım adı direkt kaplama sequence adı mı?
                    "Kaplama Öncesi Test", "Kaplama Sonrası Test" → True
                    NOT: Precondition'da kaplama yazan normal adımlar
                    buraya TAKILMAZ — onlar normal numara alır.

        Katman 2 — Adımın çağırdığı sequence kaplama mı?
                    Adım "AlinkV3R Testi" adını taşısa bile,
                    çağırdığı sequence "Kaplama Öncesi Test" ise → True
        """
        # Katman 1: Adım adı kontrolü
        name_lower = step_clean_name.lower().strip()
        for kw in self.KAPLAMA_KEYWORDS:
            if name_lower == kw or name_lower.startswith(kw) or kw in name_lower:
                return True

        # Katman 2: Çağrılan sequence adı kontrolü
        if called_seq_raw:
            called_lower = self.clean_name(called_seq_raw).lower().strip()
            for kw in self.KAPLAMA_KEYWORDS:
                if called_lower == kw or called_lower.startswith(kw) or kw in called_lower:
                    return True

        return False

    def is_skip_step(self, name):
        """
        Bu adım tamamen atlanır mı?
        Sadece '12.3.1' veya '12.3' gibi noktalı hiyerarşik teknik isimler atlanır.
        '25. KN3-Gerilim' gibi sıralama numaralı isimler ATLANMAZ —
        clean_name zaten başındaki '25.' numarasını temizler, içine girilir.
        """
        # 12.3 veya 12.3.1 gibi çok noktalı teknik hiyerarşi — gerçek teknik isim
        if re.match(r'^\d+\.\d+', name):
            return True
        return False

    def is_enabled(self, step):
        """Result Recording Enabled olan adım mı?"""
        try:
            if step is None:
                return False
            if not step.Name or not step.Name.strip():
                return False
            if step.ResultRecordingOption != 1:
                return False
            return True
        except:
            return False

    def get_seq_call_name(self, step):
        """Adımın bir Sequence Call olup olmadığını ve hangi sequence'ı çağırdığını döndürür."""
        try:
            prop = step.AsPropertyObject()
            for param in ("TS.SData.SeqName", "Module.SeqName"):
                if prop.Exists(param, 0):
                    val = prop.GetValString(param, 0).strip()
                    if val:
                        return prop, param, val
        except:
            pass
        return None, None, None

    def make_id(self, parent_id, child_index, target_len):
        """
        Hiyerarşik ID üretir.

        parent_id  : üst seviyenin tam ID string'i  (örn. "02000000")
        child_index: bu seviyedeki sıra no (1, 2, 3…)
        target_len : toplam hane sayısı (örn. 8)

        Her 2 hane bir "blok". İlk sıfır blok bulunur ve child_index yazılır.

        Örnek — 8 hane (4 blok):
          parent=""         → "02000000"  (blok 0 = 02)
          parent="02000000" → "02010000"  (blok 1 = 01)
          parent="02010000" → "02010100"  (blok 2 = 01)
          parent="02010100" → "02010101"  (blok 3 = 01)
        """
        chunk_count = target_len // 2

        if not parent_id:
            # Level 1 — ilk blok
            chunks = ["00"] * chunk_count
            chunks[0] = str(child_index).zfill(2)
            return "".join(chunks)

        # Parent'ı bloklara böl
        chunks = [parent_id[i:i+2] for i in range(0, len(parent_id), 2)]

        # İlk "00" bloğunu bul ve yaz
        for i in range(chunk_count):
            if chunks[i] == "00":
                chunks[i] = str(child_index).zfill(2)
                return "".join(chunks)

        # Tüm bloklar doluysa son bloğu override et (derinlik sınırına ulaşıldı)
        chunks[-1] = str(child_index).zfill(2)
        return "".join(chunks)

    def number_sequence(self, seq_file, seq, parent_id, target_len, seq_name_map, depth=0):
        """
        Bir sequence'ın tüm adımlarını hiyerarşik olarak numaralandırır.

        seq_name_map: { temiz_seq_ismi -> yeni_numaralı_isim }
                      sequence isimleri de güncellensin diye tutulur.
        """
        for group in [0, 1, 2]:
            try:
                step_count = seq.GetNumSteps(group)
            except:
                continue

            enabled_index = 1  # Bu level'daki enabled adım sayacı

            for j in range(step_count):
                try:
                    step = seq.GetStep(j, group)
                except:
                    continue

                raw_name = step.Name.strip()
                clean = self.clean_name(raw_name)

                if not clean:
                    continue

                # Sequence call'u ÖNCEDEN oku — kaplama kararı için gerekli
                prop, param, called_seq_raw = self.get_seq_call_name(step)

                # ── KAPLAMA KONTROLÜ ──────────────────────────────────────────
                # Adım adına bakma, çağırdığı sequence'a da bak (Katman 2).
                # "AlinkV3R Testi" adında bir adım "Kaplama Öncesi Test"i
                # çağırıyorsa o da kaplama adımı sayılır → numara konmaz.
                if self.is_kaplama_block(clean, called_seq_raw, step):
                    # Adım adına dokunma — olduğu gibi kalsın
                    # Ama çağırdığı sequence'ın içine gir ve numaralandır
                    if prop is not None:
                        called_clean = self.clean_name(called_seq_raw)
                        if not called_clean:
                            called_clean = called_seq_raw.strip()
                        called_seq = None
                        for si in range(seq_file.NumSequences):
                            try:
                                s = seq_file.GetSequence(si)
                                if self.clean_name(s.Name).lower() == called_clean.lower():
                                    called_seq = s
                                    break
                            except:
                                pass
                        if called_seq is not None:
                            self.number_sequence(
                                seq_file, called_seq, parent_id="",
                                target_len=target_len, seq_name_map=seq_name_map, depth=0
                            )
                    continue

                if self.is_skip_step(clean):
                    # Sadece numarayı sil, adım adını temiz bırak
                    if step.Name != clean:
                        step.Name = clean
                    continue

                if self.is_enabled(step):
                    # Bu adımın ID'sini üret
                    step_id = self.make_id(
                        parent_id, enabled_index, target_len)
                    new_name = f"[{step_id}] {clean}"
                    enabled_index += 1
                else:
                    # Numarasız — sadece temiz isim
                    step_id = None
                    new_name = clean

                if step.Name != new_name:
                    step.Name = new_name

                # prop/param/called_seq_raw zaten yukarıda okundu
                if prop is None:
                    continue

                called_clean = self.clean_name(called_seq_raw)
                if not called_clean:
                    called_clean = called_seq_raw.strip()

                if self.is_skip_step(called_clean):
                    continue

                # Çağrılan sequence'ı bul — hem temiz isimle hem ham isimle dene
                called_seq = None
                for si in range(seq_file.NumSequences):
                    try:
                        s = seq_file.GetSequence(si)
                        s_clean = self.clean_name(s.Name).lower()
                        if s_clean == called_clean.lower() or s.Name.strip().lower() == called_seq_raw.strip().lower():
                            called_seq = s
                            break
                    except:
                        pass

                if called_seq is None:
                    continue  # Harici dosyada, atla

                # Sequence'ın orijinal adı noktalı format mı? (ör: "25. KN3-Gerilim")
                # Eğer öyleyse adına dokunma, sadece içine gir
                seq_has_dot_prefix = bool(
                    re.match(r'^\d{1,2}\.\s', called_seq.Name.strip()))

                if step_id is not None:
                    if seq_has_dot_prefix:
                        # Adını değiştirme, call referansını da bozma
                        # Sadece içine gir ve step_id ile sırala
                        self.number_sequence(
                            seq_file, called_seq, step_id, target_len, seq_name_map, depth + 1
                        )
                    else:
                        # Normal akış — sequence adını ve call referansını güncelle
                        new_call_name = f"[{step_id}] {called_clean}"
                        if called_seq_raw != new_call_name:
                            prop.SetValString(param, 0, new_call_name)
                        if called_seq.Name != new_call_name:
                            called_seq.Name = new_call_name
                        seq_name_map[called_clean.lower()] = new_call_name
                        self.number_sequence(
                            seq_file, called_seq, step_id, target_len, seq_name_map, depth + 1
                        )
                else:
                    # Disabled step'in sequence call'u — numarasız referans
                    if not seq_has_dot_prefix:
                        new_call_name = called_clean
                        if called_seq_raw != new_call_name:
                            prop.SetValString(param, 0, new_call_name)

    # =========================================================================
    # DOSYA İŞLE — ANA BUTON
    # =========================================================================
    def process_file(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("TestStand Sequence", "*.seq")])
        if not file_path:
            return

        target_len = int(self.digit_var.get())
        if target_len % 2 != 0:
            messagebox.showwarning(
                "UYARI", "Hane sayısı çift sayı olmalıdır (Örn: 6, 8, 10).")
            return

        seq_file = None

        try:
            seq_file = self.engine.GetSequenceFileEx(file_path)

            # MainSequence'ı bul
            main_seq = None
            for i in range(seq_file.NumSequences):
                try:
                    s = seq_file.GetSequence(i)
                    if "mainsequence" in s.Name.lower():
                        main_seq = s
                        break
                except:
                    pass

            if main_seq is None:
                messagebox.showwarning("UYARI", "MainSequence bulunamadı!")
                self.engine.ReleaseSequenceFileEx(seq_file)
                return

            # Hiyerarşik numaralandırmayı başlat
            seq_name_map = {}
            self.number_sequence(
                seq_file, main_seq, parent_id="", target_len=target_len,
                seq_name_map=seq_name_map, depth=0
            )

            # Masaüstüne kaydet
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            file_name = f"{self.windows_user}_{target_len}HANE_{timestamp}.seq"
            out_path = os.path.join(self.desktop, file_name)

            seq_file.Save(out_path)
            self.engine.ReleaseSequenceFileEx(seq_file)
            seq_file = None

            messagebox.showinfo(
                "✅ İŞLEM BAŞARILI",
                f"• Hiyerarşik numaralandırma tamamlandı!\n"
                f"• Kaydedilen Dosya: {file_name}\n"
                f"• Konum: Masaüstü"
            )

        except Exception as e:
            if seq_file:
                try:
                    self.engine.ReleaseSequenceFileEx(seq_file)
                except:
                    pass
            messagebox.showerror("❌ HATA", f"TestStand API Hatası:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AGS_MEOS_V2_2(root)
    root.mainloop()
