import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime
import os
import csv
import re

class EnvanterTakipSistemi:
    def __init__(self, root):
        self.root = root
        self.root.title("Bilgisayar Envanter Takip Sistemi")
        self.root.geometry("1400x900")
        self.root.configure(bg='#f0f0f0')
        
        # Dosya yolları
        self.excel_dosya = "envanter.xlsx"
        self.log_dosya = "log.txt"
        self.yedek_dosya = "yedek.csv"
        
        # Sıralama değişkenleri
        self.siralama_sutun = None
        self.siralama_ters = False
        
        # DataFrame oluştur
        self.df = self.excel_yukle()
        
        # GUI oluştur
        self.gui_olustur()
        
        # Tabloyu güncelle
        self.tabloyu_guncelle()
        
    def excel_yukle(self):
        """Excel dosyasını yükle veya yeni oluştur"""
        try:
            if os.path.exists(self.excel_dosya):
                df = pd.read_excel(self.excel_dosya)
                # NaN değerleri boş string ile değiştir
                df = df.fillna('')
            else:
                # Yeni DataFrame oluştur
                df = pd.DataFrame(columns=[
                    'ID', 'Cihaz Adı', 'Tür', 'Marka', 'Model', 
                    'Seri No', 'Zimmetli Personel', 'Teslim Tarihi', 
                    'Durum', 'Notlar'
                ])
        except Exception as e:
            messagebox.showerror("Hata", f"Excel dosyası yüklenirken hata: {str(e)}")
            df = pd.DataFrame(columns=[
                'ID', 'Cihaz Adı', 'Tür', 'Marka', 'Model', 
                'Seri No', 'Zimmetli Personel', 'Teslim Tarihi', 
                'Durum', 'Notlar'
            ])
        return df
    
    def tarih_dogrula(self, tarih_str):
        """Tarih formatını doğrula (gg.aa.yyyy)"""
        if not tarih_str.strip():
            return True  # Boş tarih kabul edilir (otomatik doldurulur)
        
        # Regex ile format kontrolü
        tarih_pattern = r'^(\d{1,2})\.(\d{1,2})\.(\d{4})$'
        match = re.match(tarih_pattern, tarih_str)
        
        if not match:
            return False
        
        gun, ay, yil = map(int, match.groups())
        
        # Temel tarih kontrolleri
        if ay < 1 or ay > 12:
            return False
        if gun < 1 or gun > 31:
            return False
        if yil < 1900 or yil > 2100:
            return False
        
        # Aya göre gün kontrolü
        aylik_gunler = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]  # Şubat için 29 (artık yıl hesabı basit)
        if gun > aylik_gunler[ay - 1]:
            return False
        
        return True
    
    def seri_no_kontrol(self, seri_no, guncel_id=None):
        """Seri numarası tekrarını kontrol et"""
        if not seri_no.strip():
            return True  # Boş seri no kabul edilir
        
        # Mevcut kayıtlarda aynı seri no var mı kontrol et
        # NaN değerleri ve string dönüşümü için güvenli karşılaştırma
        ayni_seri = self.df[self.df['Seri No'].astype(str).str.lower() == seri_no.lower()]
        
        # Güncelleme işleminde kendi kaydını hariç tut
        if guncel_id is not None:
            ayni_seri = ayni_seri[ayni_seri['ID'] != guncel_id]
        
        return len(ayni_seri) == 0
    
    def log_boyut_kontrol(self):
        """Log dosyası boyutunu kontrol et ve gerekirse yeni dosya oluştur"""
        try:
            if os.path.exists(self.log_dosya):
                boyut = os.path.getsize(self.log_dosya) / (1024 * 1024)  # MB cinsinden
                
                if boyut > 1:  # 1 MB'tan büyükse
                    # Eski dosyayı yedekle
                    yedek_adi = f"log_yedek_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
                    os.rename(self.log_dosya, yedek_adi)
                    
                    # Yeni log dosyası başlat
                    with open(self.log_dosya, 'w', encoding='utf-8') as f:
                        f.write(f"[{datetime.now().strftime('%d.%m.%Y %H:%M:%S')}] Log dosyası yenilendi. Eski log: {yedek_adi}\n")
        except Exception as e:
            print(f"Log boyut kontrolü sırasında hata: {str(e)}")
    
    def gui_olustur(self):
        """Ana GUI arayüzünü oluştur"""
        # Ana frame
        ana_frame = tk.Frame(self.root, bg='#f0f0f0')
        ana_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Başlık
        baslik = tk.Label(ana_frame, text="BİLGİSAYAR ENVANTER TAKİP SİSTEMİ", 
                         font=('Arial', 16, 'bold'), bg='#f0f0f0', fg='#2c3e50')
        baslik.pack(pady=(0, 20))
        
        # Sol panel - Veri girişi
        sol_frame = tk.Frame(ana_frame, bg='#ffffff', relief=tk.RAISED, bd=2)
        sol_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # Veri giriş formu
        self.veri_giris_formu(sol_frame)
        
        # Sağ panel - Tablo ve kontroller
        sag_frame = tk.Frame(ana_frame, bg='#ffffff', relief=tk.RAISED, bd=2)
        sag_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # Kontrol paneli
        self.kontrol_paneli(sag_frame)
        
        # Tablo
        self.tablo_olustur(sag_frame)
        
    def veri_giris_formu(self, parent):
        """Veri giriş formunu oluştur"""
        form_frame = tk.Frame(parent, bg='#ffffff')
        form_frame.pack(fill=tk.BOTH, padx=15, pady=15)
        
        # Başlık
        tk.Label(form_frame, text="YENİ CİHAZ EKLE", font=('Arial', 12, 'bold'), 
                bg='#ffffff', fg='#34495e').pack(pady=(0, 15))
        
        # Form alanları
        self.form_alanlari = {}
        
        alanlar = [
            ('Cihaz Adı:', 'cihaz_adi'),
            ('Tür:', 'tur'),
            ('Marka:', 'marka'),
            ('Model:', 'model'),
            ('Seri No:', 'seri_no'),
            ('Zimmetli Personel:', 'personel'),
            ('Teslim Tarihi (gg.aa.yyyy):', 'teslim_tarihi'),
            ('Notlar:', 'notlar')
        ]
        
        for label_text, alan_key in alanlar:
            tk.Label(form_frame, text=label_text, bg='#ffffff', 
                    font=('Arial', 10)).pack(anchor=tk.W, pady=(5, 0))
            
            if alan_key == 'tur':
                # Dropdown menü
                self.form_alanlari[alan_key] = ttk.Combobox(form_frame, width=25)
                self.form_alanlari[alan_key]['values'] = ('Bilgisayar', 'Yazıcı', 'Tarayıcı', 
                                                         'Ağ Cihazı', 'Monitör', 'Diğer')
                self.form_alanlari[alan_key].pack(pady=(0, 10), fill=tk.X)
            elif alan_key == 'notlar':
                # Metin alanı
                self.form_alanlari[alan_key] = tk.Text(form_frame, height=3, width=25)
                self.form_alanlari[alan_key].pack(pady=(0, 10), fill=tk.X)
            else:
                # Normal giriş alanı
                self.form_alanlari[alan_key] = tk.Entry(form_frame, width=25)
                self.form_alanlari[alan_key].pack(pady=(0, 10), fill=tk.X)
                
                # Tarih alanı için placeholder
                if alan_key == 'teslim_tarihi':
                    self.form_alanlari[alan_key].insert(0, "Boş bırakılırsa bugün")
                    self.form_alanlari[alan_key].config(fg='gray')
                    
                    def on_focus_in(event, entry=self.form_alanlari[alan_key]):
                        if entry.get() == "Boş bırakılırsa bugün":
                            entry.delete(0, tk.END)
                            entry.config(fg='black')
                    
                    def on_focus_out(event, entry=self.form_alanlari[alan_key]):
                        if not entry.get():
                            entry.insert(0, "Boş bırakılırsa bugün")
                            entry.config(fg='gray')
                    
                    self.form_alanlari[alan_key].bind('<FocusIn>', on_focus_in)
                    self.form_alanlari[alan_key].bind('<FocusOut>', on_focus_out)
        
        # Durum seçimi
        tk.Label(form_frame, text="Durum:", bg='#ffffff', 
                font=('Arial', 10)).pack(anchor=tk.W, pady=(5, 0))
        self.form_alanlari['durum'] = ttk.Combobox(form_frame, width=25)
        self.form_alanlari['durum']['values'] = ('Çalışıyor', 'Arızalı', 'Tamirde', 'Kullanım Dışı')
        self.form_alanlari['durum'].set('Çalışıyor')
        self.form_alanlari['durum'].pack(pady=(0, 15), fill=tk.X)
        
        # Butonlar
        buton_frame = tk.Frame(form_frame, bg='#ffffff')
        buton_frame.pack(fill=tk.X, pady=10)
        
        tk.Button(buton_frame, text="CİHAZ EKLE", command=self.cihaz_ekle,
                 bg='#27ae60', fg='white', font=('Arial', 10, 'bold'),
                 height=2).pack(fill=tk.X, pady=(0, 5))
        
        tk.Button(buton_frame, text="FORMU TEMİZLE", command=self.formu_temizle,
                 bg='#f39c12', fg='white', font=('Arial', 10, 'bold'),
                 height=2).pack(fill=tk.X)
        
    def kontrol_paneli(self, parent):
        """Kontrol panelini oluştur"""
        kontrol_frame = tk.Frame(parent, bg='#ffffff')
        kontrol_frame.pack(fill=tk.X, padx=15, pady=15)
        
        # Başlık
        tk.Label(kontrol_frame, text="KONTROL PANELİ", font=('Arial', 12, 'bold'), 
                bg='#ffffff', fg='#34495e').pack(pady=(0, 10))
        
        # Üst satır butonları
        ust_buton_frame = tk.Frame(kontrol_frame, bg='#ffffff')
        ust_buton_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Button(ust_buton_frame, text="GÜNCELLE", command=self.secili_kayit_guncelle,
                 bg='#3498db', fg='white', font=('Arial', 9, 'bold')).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(ust_buton_frame, text="SİL", command=self.secili_kayit_sil,
                 bg='#e74c3c', fg='white', font=('Arial', 9, 'bold')).pack(side=tk.LEFT, padx=5)
        
        tk.Button(ust_buton_frame, text="YEDEKLE", command=self.veri_yedekle,
                 bg='#9b59b6', fg='white', font=('Arial', 9, 'bold')).pack(side=tk.LEFT, padx=5)
        
        tk.Button(ust_buton_frame, text="RAPOR", command=self.rapor_olustur,
                 bg='#1abc9c', fg='white', font=('Arial', 9, 'bold')).pack(side=tk.LEFT, padx=5)
        
        # Filtreleme ve arama alanı
        filtre_frame = tk.Frame(kontrol_frame, bg='#ffffff')
        filtre_frame.pack(fill=tk.X, pady=10)
        
        # İlk satır - Genel filtre ve arama
        filtre_satir1 = tk.Frame(filtre_frame, bg='#ffffff')
        filtre_satir1.pack(fill=tk.X, pady=(0, 5))
        
        tk.Label(filtre_satir1, text="Filtrele:", bg='#ffffff', 
                font=('Arial', 10)).pack(side=tk.LEFT, padx=(0, 5))
        
        self.filtre_combo = ttk.Combobox(filtre_satir1, width=15)
        self.filtre_combo['values'] = ('Tümü', 'Bilgisayar', 'Yazıcı', 'Tarayıcı', 
                                      'Ağ Cihazı', 'Monitör', 'Çalışıyor', 'Arızalı', 'Tamirde')
        self.filtre_combo.set('Tümü')
        self.filtre_combo.bind('<<ComboboxSelected>>', self.filtrele)
        self.filtre_combo.pack(side=tk.LEFT, padx=5)
        
        tk.Label(filtre_satir1, text="Genel Ara:", bg='#ffffff', 
                font=('Arial', 10)).pack(side=tk.LEFT, padx=(20, 5))
        
        self.arama_entry = tk.Entry(filtre_satir1, width=20)
        self.arama_entry.bind('<KeyRelease>', self.ara)
        self.arama_entry.pack(side=tk.LEFT, padx=5)
        
        # İkinci satır - Gelişmiş arama
        filtre_satir2 = tk.Frame(filtre_frame, bg='#ffffff')
        filtre_satir2.pack(fill=tk.X, pady=5)
        
        tk.Label(filtre_satir2, text="Arama Alanı:", bg='#ffffff', 
                font=('Arial', 10)).pack(side=tk.LEFT, padx=(0, 5))
        
        self.arama_alan_combo = ttk.Combobox(filtre_satir2, width=15)
        self.arama_alan_combo['values'] = ('Tüm Alanlar', 'Cihaz Adı', 'Marka', 'Model', 
                                          'Seri No', 'Zimmetli Personel', 'Notlar')
        self.arama_alan_combo.set('Tüm Alanlar')
        self.arama_alan_combo.bind('<<ComboboxSelected>>', self.ara)
        self.arama_alan_combo.pack(side=tk.LEFT, padx=5)
        
        tk.Label(filtre_satir2, text="Gelişmiş Ara:", bg='#ffffff', 
                font=('Arial', 10)).pack(side=tk.LEFT, padx=(20, 5))
        
        self.gelismis_arama_entry = tk.Entry(filtre_satir2, width=20)
        self.gelismis_arama_entry.bind('<KeyRelease>', self.gelismis_ara)
        self.gelismis_arama_entry.pack(side=tk.LEFT, padx=5)
        
        tk.Button(filtre_satir2, text="TEMİZLE", command=self.filtreleri_temizle,
                 bg='#95a5a6', fg='white', font=('Arial', 8)).pack(side=tk.LEFT, padx=10)
        
    def tablo_olustur(self, parent):
        """Veri tablosunu oluştur"""
        tablo_frame = tk.Frame(parent, bg='#ffffff')
        tablo_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))
        
        # Treeview oluştur
        self.kolonlar = ('ID', 'Cihaz Adı', 'Tür', 'Marka', 'Model', 'Seri No', 
                        'Zimmetli Personel', 'Teslim Tarihi', 'Durum', 'Notlar')
        
        self.tablo = ttk.Treeview(tablo_frame, columns=self.kolonlar, show='headings', height=20)
        
        # Kolon başlıklarını ayarla ve sıralama ekle
        for kolon in self.kolonlar:
            self.tablo.heading(kolon, text=kolon, command=lambda c=kolon: self.sutun_sirala(c))
            
            # Dinamik genişlik ayarı
            if kolon == 'ID':
                self.tablo.column(kolon, width=50, minwidth=40)
            elif kolon in ['Cihaz Adı', 'Zimmetli Personel']:
                self.tablo.column(kolon, width=180, minwidth=120)
            elif kolon == 'Notlar':
                self.tablo.column(kolon, width=200, minwidth=150)
            elif kolon in ['Seri No', 'Teslim Tarihi']:
                self.tablo.column(kolon, width=120, minwidth=100)
            else:
                self.tablo.column(kolon, width=100, minwidth=80)
        
        # Scrollbar ekle
        v_scrollbar = ttk.Scrollbar(tablo_frame, orient=tk.VERTICAL, command=self.tablo.yview)
        h_scrollbar = ttk.Scrollbar(tablo_frame, orient=tk.HORIZONTAL, command=self.tablo.xview)
        self.tablo.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # Grid layout
        self.tablo.grid(row=0, column=0, sticky='nsew')
        v_scrollbar.grid(row=0, column=1, sticky='ns')
        h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        # Grid weight ayarları
        tablo_frame.grid_rowconfigure(0, weight=1)
        tablo_frame.grid_columnconfigure(0, weight=1)
        
        # Çift tıklama eventi
        self.tablo.bind('<Double-1>', self.kayit_duzenle)
        
    def sutun_sirala(self, sutun):
        """Sütuna göre sıralama yap"""
        try:
            # Sıralama yönünü belirle
            if self.siralama_sutun == sutun:
                self.siralama_ters = not self.siralama_ters
            else:
                self.siralama_ters = False
            
            self.siralama_sutun = sutun
            
            # DataFrame'i sırala
            if sutun in ['ID']:
                # Sayısal sıralama
                siralanmis = self.df.sort_values(by=sutun, ascending=not self.siralama_ters, 
                                               key=lambda x: pd.to_numeric(x, errors='coerce'))
            else:
                # Alfabetik sıralama
                siralanmis = self.df.sort_values(by=sutun, ascending=not self.siralama_ters, 
                                               key=lambda x: x.astype(str).str.lower())
            
            # Tabloyu güncelle
            self.tabloyu_guncelle(siralanmis)
            
            # Sıralama göstergesi
            for kolon in self.kolonlar:
                if kolon == sutun:
                    yon = " ↓" if self.siralama_ters else " ↑"
                    self.tablo.heading(kolon, text=f"{kolon}{yon}")
                else:
                    self.tablo.heading(kolon, text=kolon)
                    
        except Exception as e:
            messagebox.showerror("Hata", f"Sıralama sırasında hata: {str(e)}")
    
    def cihaz_ekle(self):
        """Yeni cihaz ekle"""
        try:
            # Form verilerini al
            veriler = {}
            for alan, widget in self.form_alanlari.items():
                if isinstance(widget, tk.Text):
                    veriler[alan] = widget.get(1.0, tk.END).strip()
                else:
                    deger = widget.get().strip()
                    # Placeholder kontrolü
                    if alan == 'teslim_tarihi' and deger == "Boş bırakılırsa bugün":
                        deger = ""
                    veriler[alan] = deger
            
            # Zorunlu alanları kontrol et
            if not veriler['cihaz_adi'] or not veriler['tur']:
                messagebox.showwarning("Uyarı", "Cihaz adı ve tür alanları zorunludur!")
                return
            
            # Tarih doğrulama
            if veriler['teslim_tarihi'] and not self.tarih_dogrula(veriler['teslim_tarihi']):
                messagebox.showerror("Hata", "Geçersiz tarih formatı! Lütfen gg.aa.yyyy formatında girin.")
                return
            
            # Seri no tekrar kontrolü
            if veriler['seri_no'] and not self.seri_no_kontrol(veriler['seri_no']):
                messagebox.showerror("Hata", "Bu seri numarası zaten sistemde mevcut!")
                return
            
            # Yeni ID oluştur
            if len(self.df) == 0:
                yeni_id = 1
            else:
                yeni_id = int(self.df['ID'].max()) + 1
            
            # Teslim tarihi kontrolü
            teslim_tarihi = veriler.get('teslim_tarihi', '').strip()
            if not teslim_tarihi:
                teslim_tarihi = datetime.now().strftime("%d.%m.%Y")
            
            # Yeni satır oluştur - boş değerleri string olarak ayarla
            yeni_satir = {
                'ID': yeni_id,
                'Cihaz Adı': veriler['cihaz_adi'] or '',
                'Tür': veriler['tur'] or '',
                'Marka': veriler['marka'] or '',
                'Model': veriler['model'] or '',
                'Seri No': veriler['seri_no'] or '',
                'Zimmetli Personel': veriler['personel'] or '',
                'Teslim Tarihi': teslim_tarihi,
                'Durum': veriler['durum'] or 'Çalışıyor',
                'Notlar': veriler['notlar'] or ''
            }
            
            # DataFrame'e ekle
            self.df = pd.concat([self.df, pd.DataFrame([yeni_satir])], ignore_index=True)
            
            # NaN değerleri temizle
            self.df = self.df.fillna('')
            
            # Excel'e kaydet
            self.excel_kaydet()
            
            # Log'a kaydet
            self.log_kaydet(f"Yeni cihaz eklendi: {veriler['cihaz_adi']} (ID: {yeni_id})")
            
            # Tabloyu güncelle
            self.tabloyu_guncelle()
            
            # Formu temizle
            self.formu_temizle()
            
            messagebox.showinfo("Başarılı", "Cihaz başarıyla eklendi!")
            
        except Exception as e:
            messagebox.showerror("Hata", f"Cihaz eklenirken hata oluştu: {str(e)}")
    
    def formu_temizle(self):
        """Form alanlarını temizle"""
        for alan, widget in self.form_alanlari.items():
            if isinstance(widget, tk.Text):
                widget.delete(1.0, tk.END)
            else:
                widget.delete(0, tk.END)
        
        # Durum varsayılan değeri
        self.form_alanlari['durum'].set('Çalışıyor')
        
        # Tarih placeholder'ı geri koy
        self.form_alanlari['teslim_tarihi'].insert(0, "Boş bırakılırsa bugün")
        self.form_alanlari['teslim_tarihi'].config(fg='gray')
    
    def tabloyu_guncelle(self, veri=None):
        """Tabloyu güncelle"""
        # Mevcut verileri temizle
        for item in self.tablo.get_children():
            self.tablo.delete(item)
        
        # Kullanılacak veriyi belirle
        if veri is None:
            veri = self.df
        
        # Yeni verileri ekle
        for index, row in veri.iterrows():
            values = []
            for kolon in self.kolonlar:
                deger = row.get(kolon, '')
                # NaN veya None değerleri boş string'e çevir
                if pd.isna(deger) or deger is None:
                    deger = ''
                values.append(str(deger))
            
            self.tablo.insert('', 'end', values=values)
    
    def excel_kaydet(self):
        """DataFrame'i Excel dosyasına kaydet"""
        try:
            # NaN değerleri temizle
            df_temiz = self.df.fillna('')
            df_temiz.to_excel(self.excel_dosya, index=False)
        except Exception as e:
            messagebox.showerror("Hata", f"Excel dosyası kaydedilirken hata: {str(e)}")
    
    def log_kaydet(self, mesaj):
        """Log dosyasına kayıt yap"""
        try:
            # Log boyutunu kontrol et
            self.log_boyut_kontrol()
            
            with open(self.log_dosya, 'a', encoding='utf-8') as f:
                timestamp = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
                f.write(f"[{timestamp}] {mesaj}\n")
        except Exception as e:
            print(f"Log kaydedilirken hata: {str(e)}")
    
    def filtrele(self, event=None):
        """Tabloyu filtrele"""
        secim = self.filtre_combo.get()
        
        if secim == 'Tümü':
            self.tabloyu_guncelle()
        else:
            if secim in ['Çalışıyor', 'Arızalı', 'Tamirde']:
                filtrelenmis = self.df[self.df['Durum'].astype(str) == secim]
            else:
                filtrelenmis = self.df[self.df['Tür'].astype(str) == secim]
            
            self.tabloyu_guncelle(filtrelenmis)
    
    def ara(self, event=None):
        """Genel arama yap"""
        arama_metni = self.arama_entry.get().lower()
        
        if not arama_metni:
            self.tabloyu_guncelle()
            return
        
        try:
            # Tüm kolonlarda arama yap - güvenli string dönüşümü ile
            mask = pd.Series(False, index=self.df.index)
            for kolon in self.df.columns:
                kolon_mask = self.df[kolon].astype(str).str.lower().str.contains(arama_metni, na=False, regex=False)
                mask = mask | kolon_mask
            
            filtrelenmis = self.df[mask]
            self.tabloyu_guncelle(filtrelenmis)
            
        except Exception as e:
            messagebox.showerror("Hata", f"Arama sırasında hata: {str(e)}")
    
    def gelismis_ara(self, event=None):
        """Belirli alanda arama yap"""
        arama_metni = self.gelismis_arama_entry.get().lower()
        arama_alani = self.arama_alan_combo.get()
        
        if not arama_metni:
            self.tabloyu_guncelle()
            return
        
        try:
            if arama_alani == 'Tüm Alanlar':
                # Tüm kolonlarda arama - güvenli yöntem
                mask = pd.Series(False, index=self.df.index)
                for kolon in self.df.columns:
                    kolon_mask = self.df[kolon].astype(str).str.lower().str.contains(arama_metni, na=False, regex=False)
                    mask = mask | kolon_mask
                
                filtrelenmis = self.df[mask]
            else:
                # Belirli kolonda arama - güvenli string dönüşümü
                filtrelenmis = self.df[
                    self.df[arama_alani].astype(str).str.lower().str.contains(arama_metni, na=False, regex=False)
                ]
            
            self.tabloyu_guncelle(filtrelenmis)
            
        except Exception as e:
            messagebox.showerror("Hata", f"Arama sırasında hata: {str(e)}")
    
    def filtreleri_temizle(self):
        """Tüm filtreleri temizle"""
        self.filtre_combo.set('Tümü')
        self.arama_entry.delete(0, tk.END)
        self.arama_alan_combo.set('Tüm Alanlar')
        self.gelismis_arama_entry.delete(0, tk.END)
        self.tabloyu_guncelle()
    
    def secili_kayit_guncelle(self):
        """Seçili kaydı güncelle"""
        secili = self.tablo.selection()
        if not secili:
            messagebox.showwarning("Uyarı", "Lütfen güncellemek için bir kayıt seçin!")
            return
        
        # Seçili kaydın değerlerini al
        values = self.tablo.item(secili[0])['values']
        kayit_id = int(values[0])
        
        # Güncelleme penceresi aç
        self.guncelleme_penceresi(kayit_id)
    
    def guncelleme_penceresi(self, kayit_id):
        """Kayıt güncelleme penceresi"""
        pencere = tk.Toplevel(self.root)
        pencere.title("Kayıt Güncelle")
        pencere.geometry("450x700")
        pencere.configure(bg='#ffffff')
        pencere.grab_set()  # Modal pencere
        
        # Mevcut kaydı bul
        kayit = self.df[self.df['ID'] == kayit_id].iloc[0]
        
        # Form alanları
        alanlar = {}
        
        tk.Label(pencere, text="KAYIT GÜNCELLE", font=('Arial', 14, 'bold'), 
                bg='#ffffff', fg='#34495e').pack(pady=20)
        
        # ID göster (değiştirilemez)
        id_frame = tk.Frame(pencere, bg='#ffffff')
        id_frame.pack(fill=tk.X, padx=20, pady=5)
        tk.Label(id_frame, text=f"ID: {kayit_id}", bg='#ffffff', 
                font=('Arial', 12, 'bold'), fg='#e74c3c').pack(anchor=tk.W)
        
        alan_listesi = [
            ('Cihaz Adı:', 'Cihaz Adı'),
            ('Tür:', 'Tür'),
            ('Marka:', 'Marka'),
            ('Model:', 'Model'),
            ('Seri No:', 'Seri No'),
            ('Zimmetli Personel:', 'Zimmetli Personel'),
            ('Teslim Tarihi (gg.aa.yyyy):', 'Teslim Tarihi'),
            ('Durum:', 'Durum'),
            ('Notlar:', 'Notlar')
        ]
        
        for label_text, kolon_adi in alan_listesi:
            frame = tk.Frame(pencere, bg='#ffffff')
            frame.pack(fill=tk.X, padx=20, pady=8)
            
            tk.Label(frame, text=label_text, bg='#ffffff', 
                    font=('Arial', 11, 'bold')).pack(anchor=tk.W)
            
            if kolon_adi == 'Tür':
                widget = ttk.Combobox(frame, font=('Arial', 10))
                widget['values'] = ('Bilgisayar', 'Yazıcı', 'Tarayıcı', 'Ağ Cihazı', 'Monitör', 'Diğer')
            elif kolon_adi == 'Durum':
                widget = ttk.Combobox(frame, font=('Arial', 10))
                widget['values'] = ('Çalışıyor', 'Arızalı', 'Tamirde', 'Kullanım Dışı')
            elif kolon_adi == 'Notlar':
                widget = tk.Text(frame, height=4, font=('Arial', 10))
            else:
                widget = tk.Entry(frame, font=('Arial', 10))
            
            widget.pack(fill=tk.X, pady=(2, 0))
            
            # Mevcut değeri set et - güvenli dönüşüm
            deger = kayit[kolon_adi]
            if pd.isna(deger) or deger is None:
                deger = ''
            
            if isinstance(widget, tk.Text):
                widget.insert(1.0, str(deger))
            else:
                if hasattr(widget, 'set'):
                    widget.set(str(deger))
                else:
                    widget.delete(0, tk.END)
                    widget.insert(0, str(deger))
            
            alanlar[kolon_adi] = widget
        
        # Butonlar
        buton_frame = tk.Frame(pencere, bg='#ffffff')
        buton_frame.pack(fill=tk.X, padx=20, pady=30)
        
        def guncelle():
            try:
                # Yeni değerleri al ve doğrula
                yeni_degerler = {}
                
                for kolon, widget in alanlar.items():
                    if isinstance(widget, tk.Text):
                        yeni_deger = widget.get(1.0, tk.END).strip()
                    elif hasattr(widget, 'get'):
                        yeni_deger = widget.get().strip()
                    else:
                        yeni_deger = str(widget)
                    
                    yeni_degerler[kolon] = yeni_deger
                
                # Zorunlu alan kontrolü
                if not yeni_degerler['Cihaz Adı'] or not yeni_degerler['Tür']:
                    messagebox.showerror("Hata", "Cihaz adı ve tür alanları zorunludur!")
                    return
                
                # Tarih doğrulama
                if yeni_degerler['Teslim Tarihi'] and not self.tarih_dogrula(yeni_degerler['Teslim Tarihi']):
                    messagebox.showerror("Hata", "Geçersiz tarih formatı! Lütfen gg.aa.yyyy formatında girin.")
                    return
                
                # Seri no tekrar kontrolü (kendi kaydı hariç)
                if (yeni_degerler['Seri No'] and 
                    not self.seri_no_kontrol(yeni_degerler['Seri No'], kayit_id)):
                    messagebox.showerror("Hata", "Bu seri numarası zaten başka bir cihazda mevcut!")
                    return
                
                # DataFrame'de güncelle
                for kolon, yeni_deger in yeni_degerler.items():
                    self.df.loc[self.df['ID'] == kayit_id, kolon] = yeni_deger
                
                # NaN değerleri temizle
                self.df = self.df.fillna('')
                
                # Excel'e kaydet
                self.excel_kaydet()
                
                # Log'a kaydet
                self.log_kaydet(f"Kayıt güncellendi: ID {kayit_id} - {yeni_degerler['Cihaz Adı']}")
                
                # Tabloyu güncelle
                self.tabloyu_guncelle()
                
                messagebox.showinfo("Başarılı", "Kayıt başarıyla güncellendi!")
                pencere.destroy()
                
            except Exception as e:
                messagebox.showerror("Hata", f"Güncelleme sırasında hata: {str(e)}")
        
        tk.Button(buton_frame, text="GÜNCELLE", command=guncelle,
                 bg='#27ae60', fg='white', font=('Arial', 12, 'bold'),
                 height=2).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        tk.Button(buton_frame, text="İPTAL", command=pencere.destroy,
                 bg='#e74c3c', fg='white', font=('Arial', 12, 'bold'),
                 height=2).pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(10, 0))
    
    def secili_kayit_sil(self):
        """Seçili kaydı sil"""
        secili = self.tablo.selection()
        if not secili:
            messagebox.showwarning("Uyarı", "Lütfen silmek için bir kayıt seçin!")
            return
        
        # Seçili kaydın bilgilerini al
        values = self.tablo.item(secili[0])['values']
        kayit_id = int(values[0])
        cihaz_adi = values[1]
        
        # Onay iste
        cevap = messagebox.askyesno("Onay", 
                                   f"'{cihaz_adi}' (ID: {kayit_id}) kaydını silmek istediğinizden emin misiniz?")
        if not cevap:
            return
        
        try:
            # DataFrame'den sil
            self.df = self.df[self.df['ID'] != kayit_id]
            
            # Excel'e kaydet
            self.excel_kaydet()
            
            # Log'a kaydet
            self.log_kaydet(f"Kayıt silindi: ID {kayit_id} - {cihaz_adi}")
            
            # Tabloyu güncelle
            self.tabloyu_guncelle()
            
            messagebox.showinfo("Başarılı", "Kayıt başarıyla silindi!")
            
        except Exception as e:
            messagebox.showerror("Hata", f"Silme işlemi sırasında hata: {str(e)}")
    
    def kayit_duzenle(self, event):
        """Çift tıklama ile kayıt düzenle"""
        self.secili_kayit_guncelle()
    
    def veri_yedekle(self):
        """Verileri CSV formatında yedekle"""
        try:
            # Tarihli yedek dosya adı
            tarih = datetime.now().strftime("%Y%m%d_%H%M%S")
            yedek_adi = f"yedek_{tarih}.csv"
            
            # NaN değerleri temizle
            df_temiz = self.df.fillna('')
            
            # CSV'ye kaydet
            df_temiz.to_csv(yedek_adi, index=False, encoding='utf-8-sig')
            
            # Ana yedek dosyasını da güncelle
            df_temiz.to_csv(self.yedek_dosya, index=False, encoding='utf-8-sig')
            
            self.log_kaydet(f"Veri yedeği oluşturuldu: {yedek_adi}")
            messagebox.showinfo("Başarılı", f"Veriler {yedek_adi} dosyasına yedeklendi!")
            
        except Exception as e:
            messagebox.showerror("Hata", f"Yedekleme sırasında hata: {str(e)}")
    
    def rapor_olustur(self):
        """Detaylı özet rapor oluştur"""
        try:
            # Temel istatistikler
            toplam_cihaz = len(self.df)
            
            if toplam_cihaz == 0:
                messagebox.showinfo("Bilgi", "Henüz hiç cihaz kaydı bulunmamaktadır!")
                return
                
            calisanlar = len(self.df[self.df['Durum'].astype(str) == 'Çalışıyor'])
            arizalilar = len(self.df[self.df['Durum'].astype(str) == 'Arızalı'])
            tamirde = len(self.df[self.df['Durum'].astype(str) == 'Tamirde'])
            kullanim_disi = len(self.df[self.df['Durum'].astype(str) == 'Kullanım Dışı'])
            
            # Tür bazında dağılım
            tur_dagilimi = self.df['Tür'].astype(str).value_counts().to_dict()
            
            # Durum bazında dağılım
            durum_dagilimi = self.df['Durum'].astype(str).value_counts().to_dict()
            
            # En çok cihazı olan personeller
            personel_dagilimi = self.df['Zimmetli Personel'].astype(str).value_counts().head(5).to_dict()
            
            # Rapor penceresi
            rapor_penceresi = tk.Toplevel(self.root)
            rapor_penceresi.title("Detaylı Envanter Raporu")
            rapor_penceresi.geometry("700x600")
            rapor_penceresi.configure(bg='#ffffff')
            
            # Scrollable text widget
            canvas = tk.Canvas(rapor_penceresi, bg='#ffffff')
            scrollbar = ttk.Scrollbar(rapor_penceresi, orient="vertical", command=canvas.yview)
            scrollable_frame = tk.Frame(canvas, bg='#ffffff')
            
            scrollable_frame.bind(
                "<Configure>",
                lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
            )
            
            canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)
            
            # Rapor içeriği
            rapor_text = tk.Text(scrollable_frame, font=('Courier', 11), wrap=tk.WORD, 
                               height=30, width=80, bg='#f8f9fa')
            rapor_text.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
            
            rapor_icerik = f"""
╔══════════════════════════════════════════════════════════════════════╗
║                         ENVANTER RAPORU                              ║
║                    {datetime.now().strftime("%d.%m.%Y %H:%M:%S")}                           ║
╚══════════════════════════════════════════════════════════════════════╝

📊 GENEL BİLGİLER:
{"-"*50}
• Toplam Cihaz Sayısı      : {toplam_cihaz:>10}
• Çalışır Durumda          : {calisanlar:>10} ({(calisanlar/toplam_cihaz*100):.1f}%)
• Arızalı                  : {arizalilar:>10} ({(arizalilar/toplam_cihaz*100):.1f}%)
• Tamirde                  : {tamirde:>10} ({(tamirde/toplam_cihaz*100):.1f}%)
• Kullanım Dışı            : {kullanim_disi:>10} ({(kullanim_disi/toplam_cihaz*100):.1f}%)

🖥️ TÜR BAZINDA DAĞILIM:
{"-"*50}"""
            
            for tur, sayi in tur_dagilimi.items():
                if tur and tur.strip():  # Boş değerleri atla
                    yuzde = (sayi/toplam_cihaz*100)
                    rapor_icerik += f"\n• {tur:<20} : {sayi:>5} adet ({yuzde:>5.1f}%)"
            
            rapor_icerik += f"""

📊 DURUM BAZINDA DAĞILIM:
{"-"*50}"""
            
            for durum, sayi in durum_dagilimi.items():
                if durum and durum.strip():  # Boş değerleri atla
                    yuzde = (sayi/toplam_cihaz*100)
                    rapor_icerik += f"\n• {durum:<20} : {sayi:>5} adet ({yuzde:>5.1f}%)"
            
            rapor_icerik += f"""

👥 EN ÇOK CİHAZI OLAN PERSONELLER (İLK 5):
{"-"*50}"""
            
            for personel, sayi in personel_dagilimi.items():
                if personel and personel.strip():  # Boş değerleri atla
                    rapor_icerik += f"\n• {personel:<25} : {sayi:>3} adet"
            
            # Arızalı cihazlar listesi
            arizali_cihazlar = self.df[self.df['Durum'].astype(str) == 'Arızalı']
            if len(arizali_cihazlar) > 0:
                rapor_icerik += f"""

🔧 ARIZALI CİHAZLAR LİSTESİ:
{"-"*50}"""
                for _, cihaz in arizali_cihazlar.iterrows():
                    cihaz_adi = str(cihaz['Cihaz Adı']) if not pd.isna(cihaz['Cihaz Adı']) else 'Bilinmiyor'
                    cihaz_tur = str(cihaz['Tür']) if not pd.isna(cihaz['Tür']) else 'Bilinmiyor'
                    personel = str(cihaz['Zimmetli Personel']) if not pd.isna(cihaz['Zimmetli Personel']) else 'Bilinmiyor'
                    rapor_icerik += f"\n• ID:{cihaz['ID']:>3} - {cihaz_adi} ({cihaz_tur}) - {personel}"
            
            rapor_icerik += f"""

{"-"*70}
Rapor Oluşturma Tarihi: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}
Toplam Kayıt Sayısı   : {len(self.df)}
{"-"*70}
"""
            
            rapor_text.insert(1.0, rapor_icerik)
            rapor_text.config(state=tk.DISABLED)
            
            # Pack canvas ve scrollbar
            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")
            
            # Rapor kaydet butonu
            def rapor_kaydet():
                dosya_adi = f"envanter_raporu_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
                with open(dosya_adi, 'w', encoding='utf-8') as f:
                    f.write(rapor_icerik)
                messagebox.showinfo("Başarılı", f"Rapor {dosya_adi} dosyasına kaydedildi!")
            
            buton_frame = tk.Frame(rapor_penceresi, bg='#ffffff')
            buton_frame.pack(fill=tk.X, pady=10)
            
            tk.Button(buton_frame, text="RAPORU KAYDET", command=rapor_kaydet,
                     bg='#3498db', fg='white', font=('Arial', 12, 'bold'),
                     height=2).pack(pady=10)
            
        except Exception as e:
            messagebox.showerror("Hata", f"Rapor oluştururken hata: {str(e)}")

def main():
    root = tk.Tk()
    app = EnvanterTakipSistemi(root)
    root.mainloop()

if __name__ == "__main__":
    main()