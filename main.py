# -*- coding: utf-8 -*-
"""
Kademe Derece — Android APK Uygulaması (Kivy Tabanlı)
Tüm Kurallar Dahil:
- Kontrol Günü: Her ayın 25'i (açılışta otomatik hatırlatma ve denetim).
- Bildirim Dönemi: Ayın 1'inde ofise bildirim yapılırken, devam eden ayın 15'i dahil
  (önceki ayın 16'sı ile devam eden ayın 15'i arası) kademe/derece ilerlemesi hak edişleri listelenir.
- Önceden Bildirim & Akıllı Öngörü: Terfi yıl dönümü gelen personel önceden tespit edilir.
- 1/4 Son Kademe Kuralı: 1/4 seviyesindeki personel sistemde düzenlenebilir kayıt olarak durur,
  ancak son kademe olduğu için bildirim üretilmez.
- Tam Düzenlenebilirlik: Tüm personel ve terfi satırları dokunmatik arayüzden eklenebilir/düzenlenebilir/silinebilir.
- Excel Şablon ve Çıktı: Örnek .xlsx şablonu yükleyebilir ve biçimini koruyarak Android'de Excel dosyası oluşturabilir.
"""

import os
import re
import json
import copy
import shutil
from datetime import datetime, date

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.tabbedpanel import TabbedPanel, TabbedPanelItem
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.popup import Popup
from kivy.uix.checkbox import CheckBox
from kivy.metrics import dp
from kivy.core.window import Window
from kivy.utils import platform

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import pypdf
    HAS_PYPDF = True
except ImportError:
    HAS_PYPDF = False


EK_GOSTERGE_2023_SONRASI = {
    1: 3600,
    2: 3000,
    3: 2200,
    4: 2100,
    5: 1800,
    6: 1700,
    7: 1500,
    8: 1400,
    9: 0,
    10: 0
}


def parse_tr_date(date_str):
    if not date_str:
        return None
    s = str(date_str).strip()
    for fmt in ("%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def format_tr_date(d):
    if not d:
        return ""
    if isinstance(d, str):
        return d
    return d.strftime("%d/%m/%Y")


def safe_add_years(d, years=1):
    try:
        return d.replace(year=d.year + years)
    except ValueError:
        return d.replace(month=2, day=28, year=d.year + years)


def compute_next_dk(deg, kad):
    try:
        deg = int(deg)
        kad = int(kad)
    except (ValueError, TypeError):
        return deg, kad
    if deg == 1 and kad >= 4:
        return 1, 4
    if deg > 1:
        if kad < 3:
            return deg, kad + 1
        return deg - 1, 1
    return 1, min(4, kad + 1)


def is_final_grade(deg, kad):
    try:
        return int(deg) == 1 and int(kad) >= 4
    except (ValueError, TypeError):
        return False


def get_notification_window(ref_date=None):
    if ref_date is None:
        ref_date = date.today()
    if ref_date.day >= 16:
        if ref_date.month == 12:
            ty, tm = ref_date.year + 1, 1
        else:
            ty, tm = ref_date.year, ref_date.month + 1
        start_date = date(ref_date.year, ref_date.month, 16)
        end_date = date(ty, tm, 15)
        notify_date = date(ty, tm, 1)
    else:
        if ref_date.month == 1:
            py, pm = ref_date.year - 1, 12
        else:
            py, pm = ref_date.year, ref_date.month - 1
        start_date = date(py, pm, 16)
        end_date = date(ref_date.year, ref_date.month, 15)
        notify_date = date(ref_date.year, ref_date.month, 1)
    return notify_date, start_date, end_date


class SmartEngine:
    @staticmethod
    def analyze_person(person):
        records = person.get("records", [])
        sorted_recs = sorted(
            records,
            key=lambda r: parse_tr_date(r.get("terfi_tarihi")) or date(1900, 1, 1)
        )
        person["records"] = sorted_recs
        warnings = []
        if not sorted_recs:
            return {
                "current_kha": "-",
                "current_eea": "-",
                "ek_gosterge": 0,
                "is_1_4": False,
                "last_date": "-",
                "next_projected_date": None,
                "next_projected_dk": "-",
                "next_projected_eg": 0,
                "eight_year_eta": "-",
                "warnings": ["Terfi kaydı bulunmuyor."]
            }

        last = sorted_recs[-1]
        kha_d = int(last.get("kha_d", 9))
        kha_k = int(last.get("kha_k", 1))
        eea_d = int(last.get("eea_d", kha_d))
        eea_k = int(last.get("eea_k", kha_k))
        eg = int(last.get("kha_eg", 0))
        last_dt = parse_tr_date(last.get("terfi_tarihi"))
        final_1_4 = is_final_grade(kha_d, kha_k)

        for r in sorted_recs:
            rdt = parse_tr_date(r.get("terfi_tarihi"))
            kd, kk = int(r.get("kha_d", 9)), int(r.get("kha_k", 1))
            ed, ek = int(r.get("eea_d", kd)), int(r.get("eea_k", kk))
            keg = int(r.get("kha_eg", 0))
            if (kd, kk) != (ed, ek):
                warnings.append(f"{r.get('terfi_tarihi')}: KHA ({kd}/{kk}) ile EEA ({ed}/{ek}) farklı.")
            if rdt and rdt >= date(2023, 1, 15) and kd in EK_GOSTERGE_2023_SONRASI:
                exp = EK_GOSTERGE_2023_SONRASI[kd]
                if keg != exp:
                    warnings.append(f"{r.get('terfi_tarihi')}: {kd}. derece beklenen ek göst. {exp}, kayıtlı {keg}.")

        last_8yr_dt = None
        first_dt = parse_tr_date(sorted_recs[0].get("terfi_tarihi"))
        for r in sorted_recs:
            isl = (r.get("islem") or "").lower()
            if "8 yıl" in isl or "64 md.4" in isl or "64. md. 4" in isl or "geç.36/c" in isl:
                dt_tmp = parse_tr_date(r.get("terfi_tarihi"))
                if dt_tmp:
                    last_8yr_dt = dt_tmp
        base_8yr = last_8yr_dt or first_dt
        eight_year_eta = format_tr_date(safe_add_years(base_8yr, 8)) if base_8yr else "-"

        if final_1_4:
            next_dt = None
            next_dk = "1/4 (Son Kademe)"
            next_eg = eg
        else:
            routine_dt = last_dt
            for r in reversed(sorted_recs):
                isl = (r.get("islem") or "").lower()
                if "64 md.(kademe" in isl or "64 md. (kademe" in isl or "68 md." in isl or "ilk atama" in isl:
                    cand = parse_tr_date(r.get("terfi_tarihi"))
                    if cand:
                        routine_dt = cand
                        break
            next_dt = safe_add_years(routine_dt, 1) if routine_dt else None
            while next_dt and last_dt and next_dt <= last_dt:
                next_dt = safe_add_years(next_dt, 1)
            nd, nk = compute_next_dk(kha_d, kha_k)
            next_dk = f"{nd}/{nk}"
            next_eg = EK_GOSTERGE_2023_SONRASI.get(nd, eg)

        return {
            "current_kha": f"{kha_d}/{kha_k}",
            "current_eea": f"{eea_d}/{eea_k}",
            "ek_gosterge": eg,
            "is_1_4": final_1_4,
            "last_date": format_tr_date(last_dt),
            "next_projected_date": next_dt,
            "next_projected_dk": next_dk,
            "next_projected_eg": next_eg,
            "eight_year_eta": eight_year_eta,
            "warnings": warnings
        }

    @staticmethod
    def build_notifications(people, ref_date=None):
        notify_date, start_dt, end_dt = get_notification_window(ref_date)
        results = []
        for p in people:
            info = SmartEngine.analyze_person(p)
            if info["is_1_4"]:
                continue
            matched = False
            recs = p.get("records", [])
            for idx, r in enumerate(recs):
                rdt = parse_tr_date(r.get("terfi_tarihi"))
                if rdt and start_dt <= rdt <= end_dt:
                    prev_dk = f"{recs[idx-1].get('kha_d')}/{recs[idx-1].get('kha_k')}" if idx > 0 else "-"
                    new_dk = f"{r.get('kha_d')}/{r.get('kha_k')}"
                    results.append({
                        "person_id": p["id"],
                        "ad_soyad": p["ad_soyad"],
                        "mevcut_dk": prev_dk,
                        "yeni_dk": new_dk,
                        "hak_edis_tarihi": format_tr_date(rdt),
                        "ek_gosterge": int(r.get("kha_eg", 0)),
                        "islem_turu": r.get("islem", "Kademe/Derece İlerlemesi"),
                        "kaynak": "Kayıtlı İşlem",
                        "bildirildi": bool(r.get("bildirildi", False)),
                        "record_index": idx
                    })
                    matched = True

            if not matched and info["next_projected_date"]:
                pdt = info["next_projected_date"]
                if start_dt <= pdt <= end_dt:
                    results.append({
                        "person_id": p["id"],
                        "ad_soyad": p["ad_soyad"],
                        "mevcut_dk": info["current_kha"],
                        "yeni_dk": info["next_projected_dk"],
                        "hak_edis_tarihi": format_tr_date(pdt),
                        "ek_gosterge": info["next_projected_eg"],
                        "islem_turu": "Akıllı Öngörü: Yıllık Olağan Terfi (657 SK 64/68)",
                        "kaynak": "Akıllı Öngörü",
                        "bildirildi": False,
                        "record_index": None
                    })

        results.sort(key=lambda x: (parse_tr_date(x["hak_edis_tarihi"]) or date(2099, 1, 1), x["ad_soyad"]))
        return notify_date, start_dt, end_dt, results


def get_initial_cilt1_data():
    raw = [
        ("Ali Olgun", "15/02/2007", 9, 1, "15/02/2025", 1, 4, 3600, "657 SK 64 md. (kademe terfi)"),
        ("Ayşe Moralı", "17/09/2015", 9, 1, "17/09/2026", 3, 2, 2200, "657 SK 64 md.(kademe terfi)"),
        ("Ceyda Mersin", "12/04/2023", 9, 1, "06/06/2026", 8, 3, 1400, "657 SK 64 md.(kademe terfi)"),
        ("Cüneyt Halit", "13/09/2012", 9, 1, "13/09/2026", 2, 1, 3000, "657 SK 68 md.(derece terfi)"),
        ("Ertan Heral", "11/10/1999", 9, 1, "15/01/2023", 1, 4, 3600, "Ek Gösterge Değişikliği (7417 S.K.6. MD. Gereği)"),
        ("Ertan Pollu", "14/06/2011", 9, 1, "01/04/2026", 1, 3, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Ferat Günoğul", "02/03/2016", 9, 1, "02/03/2026", 5, 3, 1800, "657 SK 64 md.(kademe terfi)"),
        ("Fethi İlerler", "08/01/1985", 10, 2, "15/01/2023", 1, 4, 3600, "Ek Gösterge Değişikliği (7417 S.K.6. MD. Gereği)"),
        ("Günce Yorum", "16/10/2019", 9, 1, "16/10/2026", 4, 1, 2100, "657 SK 68 md.(derece terfi)"),
        ("Halil Erdoğdu", "13/09/2013", 9, 1, "13/09/2026", 3, 3, 2200, "657 SK 64 md.(kademe terfi)"),
        ("Hüseyin Olurca", "29/02/2016", 9, 1, "29/08/2026", 5, 3, 1800, "7528 S.K. 20. Md. 6. Fıkrası Uyarınca 1 Derece Verilmesi (Uzman Öğretmen)"),
        ("İsa Kalıplı", "09/12/2010", 9, 1, "09/12/2026", 2, 3, 3000, "657 SK 64 md.(kademe terfi)"),
        ("Kamile Koluman", "12/09/2013", 9, 1, "12/09/2026", 3, 3, 2200, "657 SK 64 md.(kademe terfi)"),
        ("Katip Güzeloglu", "14/09/2001", 9, 1, "15/01/2023", 1, 4, 3600, "Ek Gösterge Değişikliği (7417 S.K.6. MD. Gereği)"),
        ("Kerim Kolay", "28/08/2008", 9, 1, "28/08/2026", 1, 3, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Lonca Mert", "15/04/2023", 9, 2, "10/09/2026", 7, 1, 1500, "657 SK 68 md.(derece terfi)"),
        ("Meriç Sakin", "06/09/2006", 9, 1, "06/09/2024", 1, 4, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Mesut İlkeli", "17/09/2015", 9, 1, "17/09/2026", 3, 2, 2200, "657 SK 64 md.(kademe terfi)"),
        ("Mukaddes Olumlu", "17/04/2023", 9, 1, "03/04/2026", 8, 2, 1400, "657 SK 64 md.(kademe terfi)"),
        ("Murat Yurttaş", "24/12/2009", 9, 1, "24/12/2026", 1, 3, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Muzaffer Koluman", "17/10/2019", 9, 1, "15/11/2026", 4, 1, 2100, "657 SK 68 md.(derece terfi)"),
        ("Naide Yunka", "12/09/1995", 9, 1, "15/01/2023", 1, 4, 3600, "Ek Gösterge Değişikliği (7417 S.K.6. MD. Gereği)"),
        ("Namık Keremli", "09/12/2010", 9, 1, "09/12/2026", 1, 1, 3600, "657 SK 68 md.(derece terfi)"),
        ("Namık Mülk", "10/09/2013", 9, 1, "10/09/2026", 2, 1, 3000, "657 SK 68 md.(derece terfi)"),
        ("Olcay Metin", "21/02/2006", 9, 1, "21/02/2024", 1, 4, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Ökkeş Sarı", "01/03/2016", 9, 1, "01/09/2026", 4, 1, 2100, "657 SK 68 md.(derece terfi)"),
        ("Özkan Melli", "27/09/2002", 9, 1, "15/01/2023", 1, 4, 3600, "Ek Gösterge Değişikliği (7417 S.K.6. MD. Gereği)"),
        ("Resul Derman", "03/03/2016", 9, 1, "17/09/2026", 3, 1, 2200, "7528 S.K. 20. Md. 6. Fıkrası Uyarınca 1 Derece Verilmesi (Uzman Öğretmen)"),
        ("Sadettin Figengil", "20/02/2006", 9, 1, "21/02/2023", 1, 4, 3600, "657 SK 64 md.(kademe terfi)"),
        ("Tarık Oflu", "14/06/2011", 9, 1, "26/09/2026", 2, 3, 3000, "657 SK 64. Md. 4. Fıkra (7537 SK Geçici 52. Md. gereği 8 yıldan 1 kademe)"),
        ("Tayfun Candan", "14/06/2011", 9, 1, "27/12/2024", 1, 4, 3600, "657 SK 64 md.4.fıkra (8 yıl cezası olmadığından D/K)"),
        ("Veli Karcı", "08/04/2022", 9, 1, "18/04/2026", 7, 2, 1500, "657 SK 64 md.(kademe terfi)")
    ]
    people = []
    for idx, (name, start_dt, sd, sk, last_dt, ld, lk, eg, last_desc) in enumerate(raw, start=1):
        recs = [{
            "terfi_tarihi": start_dt,
            "onay_tarihi": start_dt,
            "islem": "Kadro tahsisi - ilk atama",
            "kha_d": sd,
            "kha_k": sk,
            "eea_d": sd,
            "eea_k": sk,
            "kha_eg": 0,
            "eea_eg": 0,
            "bildirildi": True
        }]
        if last_dt != start_dt:
            recs.append({
                "terfi_tarihi": last_dt,
                "onay_tarihi": last_dt,
                "islem": last_desc,
                "kha_d": ld,
                "kha_k": lk,
                "eea_d": ld,
                "eea_k": lk,
                "kha_eg": eg,
                "eea_eg": eg,
                "bildirildi": False
            })
        people.append({
            "id": f"cilt1_{idx:02d}",
            "ad_soyad": name,
            "unvan": "Öğretmen",
            "notlar": "Cilt1.pdf kaydından aktarıldı.",
            "records": recs
        })
    return people


class KademeDereceAndroidApp(App):
    def build(self):
        self.title = "Kademe Derece"
        Window.clearcolor = (0.95, 0.96, 0.98, 1)

        if platform == "android":
            from android.permissions import request_permissions, Permission
            request_permissions([Permission.READ_EXTERNAL_STORAGE, Permission.WRITE_EXTERNAL_STORAGE])
            self.storage_dir = self.user_data_dir
            self.export_dir = "/storage/emulated/0/Download"
        else:
            self.storage_dir = os.path.dirname(os.path.abspath(__file__))
            self.export_dir = self.storage_dir

        self.data_file = os.path.join(self.storage_dir, "kademe_derece_mobil.json")
        self.template_path = ""
        self.ref_date = date.today()
        self.people = []
        self._load_data()

        root = BoxLayout(orientation="vertical", padding=dp(8), spacing=dp(6))

        # Üst Başlık ve Kontrol Tarihi
        header = BoxLayout(orientation="horizontal", size_hint_y=None, height=dp(48), spacing=dp(6))
        header.add_widget(Label(
            text="[b]KADEME DERECE[/b]",
            markup=True,
            color=(0.12, 0.31, 0.47, 1),
            font_size="18sp",
            size_hint_x=0.42
        ))
        self.date_input = TextInput(
            text=format_tr_date(self.ref_date),
            multiline=False,
            hint_text="GG/AA/YYYY",
            size_hint_x=0.33,
            font_size="14sp"
        )
        header.add_widget(self.date_input)
        btn_calc = Button(
            text="Hesapla",
            size_hint_x=0.25,
            background_color=(0.12, 0.31, 0.47, 1),
            color=(1, 1, 1, 1)
        )
        btn_calc.bind(on_release=self.on_change_date)
        header.add_widget(btn_calc)
        root.add_widget(header)

        # Durum Banner'ı
        self.banner_lbl = Label(
            text="",
            size_hint_y=None,
            height=dp(54),
            color=(0.45, 0.33, 0, 1),
            font_size="12sp",
            halign="left",
            valign="middle"
        )
        self.banner_lbl.bind(size=self.banner_lbl.setter("text_size"))
        root.add_widget(self.banner_lbl)

        # Sekmeler
        self.tabs = TabbedPanel(do_default_tab=False, tab_width=dp(115))

        # Sekme 1: Bildirim Listesi
        tab1 = TabbedPanelItem(text="Bildirimler")
        t1_box = BoxLayout(orientation="vertical", spacing=dp(6), padding=dp(4))
        t1_actions = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        btn_excel_n = Button(text="Bildirim Excel Oluştur", background_color=(0.13, 0.45, 0.27, 1))
        btn_excel_n.bind(on_release=self.export_notifications_excel)
        btn_tpl = Button(text="Şablon Seç (.xlsx)", background_color=(0.18, 0.33, 0.59, 1))
        btn_tpl.bind(on_release=self.open_template_picker)
        t1_actions.add_widget(btn_excel_n)
        t1_actions.add_widget(btn_tpl)
        t1_box.add_widget(t1_actions)

        self.notify_scroll = ScrollView()
        self.notify_list_layout = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        self.notify_list_layout.bind(minimum_height=self.notify_list_layout.setter("height"))
        self.notify_scroll.add_widget(self.notify_list_layout)
        t1_box.add_widget(self.notify_scroll)
        tab1.add_widget(t1_box)

        # Sekme 2: Personel ve Düzenleme
        tab2 = TabbedPanelItem(text="Personel")
        t2_box = BoxLayout(orientation="vertical", spacing=dp(6), padding=dp(4))
        t2_top = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        self.search_input = TextInput(hint_text="Personel ara...", multiline=False, size_hint_x=0.55)
        self.search_input.bind(text=lambda inst, val: self.refresh_people())
        btn_add_p = Button(text="+ Yeni Kişi", size_hint_x=0.22, background_color=(0.12, 0.31, 0.47, 1))
        btn_add_p.bind(on_release=self.open_add_person_popup)
        btn_all_xl = Button(text="Tam Excel", size_hint_x=0.23, background_color=(0.13, 0.45, 0.27, 1))
        btn_all_xl.bind(on_release=self.export_all_excel)
        t2_top.add_widget(self.search_input)
        t2_top.add_widget(btn_add_p)
        t2_top.add_widget(btn_all_xl)
        t2_box.add_widget(t2_top)

        self.people_scroll = ScrollView()
        self.people_list_layout = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        self.people_list_layout.bind(minimum_height=self.people_list_layout.setter("height"))
        self.people_scroll.add_widget(self.people_list_layout)
        t2_box.add_widget(self.people_scroll)
        tab2.add_widget(t2_box)

        # Sekme 3: Akıllı Denetim
        tab3 = TabbedPanelItem(text="Akıllı Denetim")
        self.audit_scroll = ScrollView()
        self.audit_list_layout = GridLayout(cols=1, spacing=dp(6), size_hint_y=None)
        self.audit_list_layout.bind(minimum_height=self.audit_list_layout.setter("height"))
        self.audit_scroll.add_widget(self.audit_list_layout)
        tab3.add_widget(self.audit_scroll)

        self.tabs.add_widget(tab1)
        self.tabs.add_widget(tab2)
        self.tabs.add_widget(tab3)
        root.add_widget(self.tabs)

        self.refresh_all()
        if self.ref_date.day == 25:
            self.show_popup("Ayın 25'i Kontrol Hatırlatması", "Bugün ayın 25'i! Yaklaşan ayın 1'i ofis bildirim listesi kontrol edilmelidir.")
        return root

    def _load_data(self):
        if os.path.exists(self.data_file):
            with open(self.data_file, "r", encoding="utf-8") as f:
                payload = json.load(f)
                self.people = payload.get("people", [])
                self.template_path = payload.get("template_path", "")
        else:
            self.people = get_initial_cilt1_data()
            self._save_data()

    def _save_data(self):
        payload = {
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "template_path": self.template_path,
            "people": self.people
        }
        with open(self.data_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)

    def show_popup(self, title, msg):
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        lbl = Label(text=msg, halign="left", valign="middle")
        lbl.bind(size=lbl.setter("text_size"))
        btn = Button(text="Tamam", size_hint_y=None, height=dp(40), background_color=(0.12, 0.31, 0.47, 1))
        box.add_widget(lbl)
        box.add_widget(btn)
        pop = Popup(title=title, content=box, size_hint=(0.88, 0.45))
        btn.bind(on_release=pop.dismiss)
        pop.open()

    def on_change_date(self, instance):
        dt = parse_tr_date(self.date_input.text)
        if not dt:
            self.show_popup("Hatalı Tarih", "Lütfen GG/AA/YYYY biçiminde geçerli bir tarih girin.")
            return
        self.ref_date = dt
        self.refresh_all()

    def refresh_all(self):
        notify_date, start_dt, end_dt, items = SmartEngine.build_notifications(self.people, self.ref_date)
        pending = sum(1 for x in items if not x["bildirildi"])
        final_cnt = sum(1 for p in self.people if SmartEngine.analyze_person(p)["is_1_4"])
        prefix = "BUGÜN AYIN 25'İ (KONTROL GÜNÜ)! " if self.ref_date.day == 25 else ""
        self.banner_lbl.text = (
            f"{prefix}Bildirim: {format_tr_date(notify_date)} | Kapsam (15'i Dahil): {format_tr_date(start_dt)} - {format_tr_date(end_dt)}\n"
            f"Bildirilecek: {pending} kişi | 1/4 Son Kademe (Bildirim Dışı): {final_cnt} kişi"
        )
        self.refresh_notifications(items)
        self.refresh_people()
        self.refresh_audit()

    def refresh_notifications(self, items):
        self.notify_list_layout.clear_widgets()
        if not items:
            self.notify_list_layout.add_widget(Label(
                text="Bu dönem için bildirim bekleyen personel bulunmuyor.",
                color=(0.3, 0.3, 0.3, 1),
                size_hint_y=None,
                height=dp(50)
            ))
            return

        for idx, it in enumerate(items, start=1):
            card = BoxLayout(orientation="vertical", size_hint_y=None, height=dp(96), padding=dp(8), spacing=dp(4))
            durum = "Bildirildi" if it["bildirildi"] else "Bildirilecek"
            txt = (
                f"[b]{idx}. {it['ad_soyad']}[/b]  ({it['mevcut_dk']} → [b]{it['yeni_dk']}[/b])\n"
                f"Tarih: {it['hak_edis_tarihi']} | Ek Göst: {it['ek_gosterge']} | {it['kaynak']} ({durum})\n"
                f"{it['islem_turu'][:65]}"
            )
            lbl = Label(text=txt, markup=True, color=(0.1, 0.1, 0.1, 1), halign="left", valign="middle", font_size="12sp")
            lbl.bind(size=lbl.setter("text_size"))
            card.add_widget(lbl)

            if not it["bildirildi"]:
                btn_done = Button(
                    text="Ofise Bildirildi İşaretle",
                    size_hint_y=None,
                    height=dp(30),
                    background_color=(0.18, 0.33, 0.59, 1)
                )
                btn_done.bind(on_release=lambda inst, item=it: self.mark_item_notified(item))
                card.add_widget(btn_done)

            self.notify_list_layout.add_widget(card)

    def mark_item_notified(self, item):
        for p in self.people:
            if p["id"] == item["person_id"]:
                if item["record_index"] is not None:
                    p["records"][item["record_index"]]["bildirildi"] = True
                else:
                    nd, nk = [int(x) for x in item["yeni_dk"].split("/")]
                    p["records"].append({
                        "terfi_tarihi": item["hak_edis_tarihi"],
                        "onay_tarihi": item["hak_edis_tarihi"],
                        "islem": "657 SK 68 md.(derece terfi)" if nk == 1 else "657 SK 64 md.(kademe terfi)",
                        "kha_d": nd,
                        "kha_k": nk,
                        "eea_d": nd,
                        "eea_k": nk,
                        "kha_eg": item["ek_gosterge"],
                        "eea_eg": item["ek_gosterge"],
                        "bildirildi": True
                    })
                break
        self._save_data()
        self.refresh_all()

    def refresh_people(self):
        self.people_list_layout.clear_widgets()
        q = self.search_input.text.strip().lower()
        for p in sorted(self.people, key=lambda x: x["ad_soyad"]):
            if q and q not in p["ad_soyad"].lower():
                continue
            info = SmartEngine.analyze_person(p)
            stat = "1/4 SON KADEME (Bildirim Yok)" if info["is_1_4"] else f"Sonraki: {format_tr_date(info['next_projected_date'])} ({info['next_projected_dk']})"
            row_btn = Button(
                text=f"{p['ad_soyad']}  |  {info['current_kha']} (Ek: {info['ek_gosterge']})\n{stat}",
                size_hint_y=None,
                height=dp(56),
                halign="left",
                valign="middle",
                background_color=(0.45, 0.45, 0.48, 1) if info["is_1_4"] else (0.15, 0.34, 0.52, 1)
            )
            row_btn.bind(size=row_btn.setter("text_size"))
            row_btn.bind(on_release=lambda inst, person=p: self.open_person_editor(person))
            self.people_list_layout.add_widget(row_btn)

    def open_person_editor(self, person):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(8))
        name_in = TextInput(text=person["ad_soyad"], multiline=False, size_hint_y=None, height=dp(38), hint_text="Adı Soyadı")
        note_in = TextInput(text=person.get("notlar", ""), multiline=False, size_hint_y=None, height=dp(38), hint_text="Notlar")
        box.add_widget(name_in)
        box.add_widget(note_in)

        rec_scroll = ScrollView()
        rec_grid = GridLayout(cols=1, spacing=dp(4), size_hint_y=None)
        rec_grid.bind(minimum_height=rec_grid.setter("height"))
        for idx, r in enumerate(person.get("records", [])):
            rb = Button(
                text=f"{r['terfi_tarihi']} | {r['kha_d']}/{r['kha_k']} (Ek:{r['kha_eg']}) - {r['islem'][:36]}",
                size_hint_y=None,
                height=dp(40),
                background_color=(0.22, 0.28, 0.36, 1)
            )
            rb.bind(on_release=lambda inst, i=idx: self.open_record_popup(person, i, pop))
            rec_grid.add_widget(rb)
        rec_scroll.add_widget(rec_grid)
        box.add_widget(rec_scroll)

        btns = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        btn_new_r = Button(text="+ Terfi Ekle", background_color=(0.13, 0.45, 0.27, 1))
        btn_save_p = Button(text="Kaydet", background_color=(0.12, 0.31, 0.47, 1))
        btn_del_p = Button(text="Kişiyi Sil", background_color=(0.72, 0.18, 0.18, 1))
        btn_close = Button(text="Kapat")
        btns.add_widget(btn_new_r)
        btns.add_widget(btn_save_p)
        btns.add_widget(btn_del_p)
        btns.add_widget(btn_close)
        box.add_widget(btns)

        pop = Popup(title=f"Düzenle: {person['ad_soyad']}", content=box, size_hint=(0.94, 0.85))

        def save_meta(inst):
            if name_in.text.strip():
                person["ad_soyad"] = name_in.text.strip()
            person["notlar"] = note_in.text.strip()
            self._save_data()
            self.refresh_all()
            pop.dismiss()

        def del_person(inst):
            self.people = [x for x in self.people if x["id"] != person["id"]]
            self._save_data()
            self.refresh_all()
            pop.dismiss()

        btn_new_r.bind(on_release=lambda inst: self.open_record_popup(person, None, pop))
        btn_save_p.bind(on_release=save_meta)
        btn_del_p.bind(on_release=del_person)
        btn_close.bind(on_release=pop.dismiss)
        pop.open()

    def open_record_popup(self, person, rec_idx, parent_pop):
        is_new = rec_idx is None
        if is_new:
            info = SmartEngine.analyze_person(person)
            nd, nk = compute_next_dk(person["records"][-1]["kha_d"], person["records"][-1]["kha_k"]) if person["records"] else (9, 1)
            rec = {
                "terfi_tarihi": format_tr_date(info["next_projected_date"]) or format_tr_date(date.today()),
                "onay_tarihi": format_tr_date(date.today()),
                "islem": "657 SK 64 md.(kademe terfi)" if nk > 1 else "657 SK 68 md.(derece terfi)",
                "kha_d": nd,
                "kha_k": nk,
                "eea_d": nd,
                "eea_k": nk,
                "kha_eg": EK_GOSTERGE_2023_SONRASI.get(nd, 0),
                "eea_eg": EK_GOSTERGE_2023_SONRASI.get(nd, 0),
                "bildirildi": False
            }
        else:
            rec = copy.deepcopy(person["records"][rec_idx])

        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(6))
        t_in = TextInput(text=rec["terfi_tarihi"], multiline=False, hint_text="Terfi Tarihi (GG/AA/YYYY)", size_hint_y=None, height=dp(38))
        i_in = TextInput(text=rec["islem"], multiline=False, hint_text="İşlem / Madde", size_hint_y=None, height=dp(38))
        dk_row = BoxLayout(size_hint_y=None, height=dp(38), spacing=dp(6))
        d_in = TextInput(text=str(rec["kha_d"]), multiline=False, hint_text="Derece")
        k_in = TextInput(text=str(rec["kha_k"]), multiline=False, hint_text="Kademe")
        eg_in = TextInput(text=str(rec["kha_eg"]), multiline=False, hint_text="Ek Gösterge")
        dk_row.add_widget(d_in)
        dk_row.add_widget(k_in)
        dk_row.add_widget(eg_in)

        box.add_widget(t_in)
        box.add_widget(i_in)
        box.add_widget(dk_row)

        btns = BoxLayout(size_hint_y=None, height=dp(42), spacing=dp(6))
        btn_ok = Button(text="Satırı Kaydet", background_color=(0.13, 0.45, 0.27, 1))
        btn_del = Button(text="Satırı Sil", background_color=(0.72, 0.18, 0.18, 1))
        btn_cancel = Button(text="İptal")
        btns.add_widget(btn_ok)
        if not is_new:
            btns.add_widget(btn_del)
        btns.add_widget(btn_cancel)
        box.add_widget(btns)

        pop = Popup(title="Terfi Satırı", content=box, size_hint=(0.9, 0.55))

        def save_rec(inst):
            if not parse_tr_date(t_in.text):
                self.show_popup("Hata", "Geçerli tarih girin (GG/AA/YYYY).")
                return
            d_val = int(d_in.text) if d_in.text.isdigit() else 9
            k_val = int(k_in.text) if k_in.text.isdigit() else 1
            eg_val = int(eg_in.text) if eg_in.text.isdigit() else 0
            new_r = {
                "terfi_tarihi": t_in.text.strip(),
                "onay_tarihi": t_in.text.strip(),
                "islem": i_in.text.strip(),
                "kha_d": d_val,
                "kha_k": k_val,
                "eea_d": d_val,
                "eea_k": k_val,
                "kha_eg": eg_val,
                "eea_eg": eg_val,
                "bildirildi": rec.get("bildirildi", False)
            }
            if is_new:
                person["records"].append(new_r)
            else:
                person["records"][rec_idx] = new_r
            self._save_data()
            self.refresh_all()
            pop.dismiss()
            parent_pop.dismiss()
            self.open_person_editor(person)

        def del_rec(inst):
            del person["records"][rec_idx]
            self._save_data()
            self.refresh_all()
            pop.dismiss()
            parent_pop.dismiss()
            self.open_person_editor(person)

        btn_ok.bind(on_release=save_rec)
        btn_del.bind(on_release=del_rec)
        btn_cancel.bind(on_release=pop.dismiss)
        pop.open()

    def open_add_person_popup(self, instance):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(8))
        n_in = TextInput(hint_text="Adı Soyadı", multiline=False, size_hint_y=None, height=dp(38))
        t_in = TextInput(text=format_tr_date(date.today()), hint_text="Tarih (GG/AA/YYYY)", multiline=False, size_hint_y=None, height=dp(38))
        dk_row = BoxLayout(size_hint_y=None, height=dp(38), spacing=dp(6))
        d_in = TextInput(text="9", hint_text="Derece", multiline=False)
        k_in = TextInput(text="1", hint_text="Kademe", multiline=False)
        dk_row.add_widget(d_in)
        dk_row.add_widget(k_in)
        box.add_widget(n_in)
        box.add_widget(t_in)
        box.add_widget(dk_row)

        btn_save = Button(text="Personeli Kaydet", size_hint_y=None, height=dp(42), background_color=(0.12, 0.31, 0.47, 1))
        box.add_widget(btn_save)
        pop = Popup(title="Yeni Personel Ekle", content=box, size_hint=(0.88, 0.52))

        def do_save(inst):
            if not n_in.text.strip() or not parse_tr_date(t_in.text):
                self.show_popup("Hata", "Ad soyad ve geçerli tarih girin.")
                return
            d_val = int(d_in.text) if d_in.text.isdigit() else 9
            k_val = int(k_in.text) if k_in.text.isdigit() else 1
            eg_val = EK_GOSTERGE_2023_SONRASI.get(d_val, 0)
            self.people.append({
                "id": f"mob_{int(datetime.now().timestamp()*1000)}",
                "ad_soyad": n_in.text.strip(),
                "unvan": "Öğretmen",
                "notlar": "Android uygulamasından eklendi.",
                "records": [{
                    "terfi_tarihi": t_in.text.strip(),
                    "onay_tarihi": t_in.text.strip(),
                    "islem": "Kadro tahsisi - ilk atama",
                    "kha_d": d_val,
                    "kha_k": k_val,
                    "eea_d": d_val,
                    "eea_k": k_val,
                    "kha_eg": eg_val,
                    "eea_eg": eg_val,
                    "bildirildi": False
                }]
            })
            self._save_data()
            self.refresh_all()
            pop.dismiss()

        btn_save.bind(on_release=do_save)
        pop.open()

    def refresh_audit(self):
        self.audit_list_layout.clear_widgets()
        for p in sorted(self.people, key=lambda x: x["ad_soyad"]):
            info = SmartEngine.analyze_person(p)
            if info["is_1_4"] or info["warnings"]:
                msg = "1/4 Son Kademe — Sistemde durur, bildirim gelmez." if info["is_1_4"] else " | ".join(info["warnings"])
                lbl = Label(
                    text=f"[b]{p['ad_soyad']}[/b] ({info['current_kha']}): {msg}",
                    markup=True,
                    color=(0.15, 0.15, 0.15, 1),
                    size_hint_y=None,
                    height=dp(46),
                    halign="left",
                    valign="middle",
                    font_size="12sp"
                )
                lbl.bind(size=lbl.setter("text_size"))
                self.audit_list_layout.add_widget(lbl)

    def open_template_picker(self, instance):
        from kivy.uix.filechooser import FileChooserListView
        box = BoxLayout(orientation="vertical", spacing=dp(6), padding=dp(8))
        fc = FileChooserListView(path=self.export_dir, filters=["*.xlsx"])
        btn_sel = Button(text="Seçili Şablonu Kullan", size_hint_y=None, height=dp(42), background_color=(0.12, 0.31, 0.47, 1))
        box.add_widget(fc)
        box.add_widget(btn_sel)
        pop = Popup(title="Örnek Excel Şablonu Seç (.xlsx)", content=box, size_hint=(0.94, 0.82))

        def pick(inst):
            if fc.selection:
                self.template_path = fc.selection[0]
                self._save_data()
                pop.dismiss()
                self.show_popup("Şablon Kaydedildi", f"Aktif şablon:\n{os.path.basename(self.template_path)}")

        btn_sel.bind(on_release=pick)
        pop.open()

    def export_notifications_excel(self, instance):
        if not HAS_OPENPYXL:
            self.show_popup("Hata", "openpyxl modülü bulunamadı.")
            return
        notify_date, start_dt, end_dt, items = SmartEngine.build_notifications(self.people, self.ref_date)
        os.makedirs(self.export_dir, exist_ok=True)
        out_path = os.path.join(self.export_dir, f"Ofis_Bildirim_{notify_date.strftime('%Y_%m_%d')}.xlsx")

        if self.template_path and os.path.exists(self.template_path):
            wb = openpyxl.load_workbook(self.template_path)
            ws = wb.active
            token_row = None
            col_map = {}
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(row=r, column=c).value
                    if isinstance(val, str):
                        if any(k in val for k in ("{BILDIRIM_TARIHI}", "{DONEM_BASLANGIC}", "{DONEM_BITIS}")):
                            ws.cell(row=r, column=c).value = (
                                val.replace("{BILDIRIM_TARIHI}", format_tr_date(notify_date))
                                .replace("{DONEM_BASLANGIC}", format_tr_date(start_dt))
                                .replace("{DONEM_BITIS}", format_tr_date(end_dt))
                            )
                        if any(tok in val for tok in ("{AD_SOYAD}", "{MEVCUT_DK}", "{YENI_DK}", "{HAK_EDIS_TARIHI}")):
                            token_row = r
                            col_map[c] = val
            if token_row:
                row_styles = {}
                for c in range(1, ws.max_column + 1):
                    src = ws.cell(row=token_row, column=c)
                    row_styles[c] = {
                        "font": copy.copy(src.font),
                        "fill": copy.copy(src.fill),
                        "border": copy.copy(src.border),
                        "alignment": copy.copy(src.alignment),
                        "number_format": src.number_format
                    }
                for idx, it in enumerate(items):
                    tr = token_row + idx
                    for c in range(1, ws.max_column + 1):
                        cell = ws.cell(row=tr, column=c)
                        st = row_styles[c]
                        cell.font = copy.copy(st["font"])
                        cell.fill = copy.copy(st["fill"])
                        cell.border = copy.copy(st["border"])
                        cell.alignment = copy.copy(st["alignment"])
                        cell.number_format = st["number_format"]
                        tpl_str = col_map.get(c, "")
                        if c == 1 and not tpl_str:
                            cell.value = idx + 1
                        elif tpl_str:
                            cell.value = (
                                tpl_str.replace("{SIRA}", str(idx + 1))
                                .replace("{AD_SOYAD}", it["ad_soyad"])
                                .replace("{MEVCUT_DK}", it["mevcut_dk"])
                                .replace("{YENI_DK}", it["yeni_dk"])
                                .replace("{HAK_EDIS_TARIHI}", it["hak_edis_tarihi"])
                                .replace("{EK_GOSTERGE}", str(it["ek_gosterge"]))
                                .replace("{ISLEM_TURU}", it["islem_turu"])
                                .replace("{DURUM}", "Bildirildi" if it["bildirildi"] else "Bildirilecek")
                            )
            wb.save(out_path)
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Ofis_Bildirim_Listesi"
            ws.append(["Sıra", "Adı Soyadı", "Mevcut D/K", "Yeni D/K", "Hak Ediş Tarihi", "Ek Gösterge", "İşlem Türü", "Durum"])
            for idx, it in enumerate(items, start=1):
                ws.append([idx, it["ad_soyad"], it["mevcut_dk"], it["yeni_dk"], it["hak_edis_tarihi"], it["ek_gosterge"], it["islem_turu"], "Bildirilecek"])
            wb.save(out_path)

        self.show_popup("Excel Oluşturuldu", f"Dosya kaydedildi:\n{out_path}")

    def export_all_excel(self, instance):
        if not HAS_OPENPYXL:
            return
        os.makedirs(self.export_dir, exist_ok=True)
        out_path = os.path.join(self.export_dir, f"Kademe_Derece_Tum_Liste_{date.today().strftime('%Y_%m_%d')}.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Personel_Listesi"
        ws.append(["Adı Soyadı", "Mevcut D/K", "Ek Gösterge", "Son Terfi", "Sonraki Hak Ediş", "Statü"])
        for p in sorted(self.people, key=lambda x: x["ad_soyad"]):
            info = SmartEngine.analyze_person(p)
            ws.append([
                p["ad_soyad"],
                info["current_kha"],
                info["ek_gosterge"],
                info["last_date"],
                "-" if info["is_1_4"] else format_tr_date(info["next_projected_date"]),
                "1/4 Son Kademe" if info["is_1_4"] else "Aktif"
            ])
        wb.save(out_path)
        self.show_popup("Tam Excel Hazır", f"Dosya kaydedildi:\n{out_path}")


if __name__ == "__main__":
    KademeDereceAndroidApp().run()
