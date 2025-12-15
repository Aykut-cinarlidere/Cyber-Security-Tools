import customtkinter as ctk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook
import os

# --- Arayüz Ayarları ---
ctk.set_appearance_mode("Dark")  # Mod: "System", "Dark", "Light"
ctk.set_default_color_theme("blue")  # Tema Rengi: "blue", "green", "dark-blue"

class ExcelUnlockerApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Pencere Yapılandırması
        self.title("Excel Koruma Kaldırıcı (Sheet Unlocker)")
        self.geometry("600x400")
        self.resizable(False, False)

        # Değişkenler
        self.selected_file_path = None

        # --- ARAYÜZ ELEMANLARI ---

        # 1. Başlık
        self.label_title = ctk.CTkLabel(self, text="Excel Sayfa Kilidi Kaldırıcı", font=("Roboto", 24, "bold"))
        self.label_title.pack(pady=30)

        # 2. Dosya Seçme Alanı
        self.frame_file = ctk.CTkFrame(self)
        self.frame_file.pack(pady=20, padx=40, fill="x")

        self.btn_select = ctk.CTkButton(self.frame_file, text="Excel Dosyası Seç (.xlsx)", command=self.select_file)
        self.btn_select.pack(side="left", padx=20, pady=20)

        self.label_path = ctk.CTkLabel(self.frame_file, text="Dosya seçilmedi...", text_color="gray")
        self.label_path.pack(side="left", padx=10)

        # 3. İşlem Butonu (Başta pasif olsun)
        self.btn_unlock = ctk.CTkButton(self, text="KİLİDİ KALDIR 🔓", command=self.unlock_file, 
                                        fg_color="green", hover_color="darkgreen", state="disabled", height=50, font=("Roboto", 16))
        self.btn_unlock.pack(pady=40)

        # 4. Durum Çubuğu
        self.label_status = ctk.CTkLabel(self, text="Hazır", text_color="silver")
        self.label_status.pack(side="bottom", pady=10)

    # --- FONKSİYONLAR ---

    def select_file(self):
        """Kullanıcının dosya seçmesini sağlayan fonksiyon"""
        filename = filedialog.askopenfilename(
            filetypes=[("Excel Dosyaları", "*.xlsx")]
        )
        
        if filename:
            self.selected_file_path = filename
            # Sadece dosya adını göstermek için (uzun yolu kesiyoruz)
            display_name = os.path.basename(filename)
            self.label_path.configure(text=f"Seçilen: {display_name}", text_color="white")
            self.btn_unlock.configure(state="normal") # Dosya seçilince butonu aktif et
            self.label_status.configure(text="Dosya yüklendi. Kilidi kaldırmak için butona basın.", text_color="cyan")
        else:
            self.label_status.configure(text="Dosya seçimi iptal edildi.")

    def unlock_file(self):
        """Asıl kırma işlemini yapan fonksiyon"""
        if not self.selected_file_path:
            return

        try:
            self.label_status.configure(text="İşleniyor...", text_color="yellow")
            self.update() # Arayüzü donmadan güncelle

            # --- SENİN YAZDIĞIN MANTIK ---
            wb = load_workbook(self.selected_file_path)
            
            # Tüm sayfaları gez ve korumayı kaldır (Daha kapsamlı)
            unlocked_count = 0
            for sheet in wb.worksheets:
                if sheet.protection.sheet:
                    sheet.protection.sheet = False
                    unlocked_count += 1
            
            # Dosyayı kaydet
            wb.save(self.selected_file_path)
            wb.close()
            # -----------------------------

            self.label_status.configure(text="BAŞARILI! Tüm kilitler kaldırıldı.", text_color="#00FF00")
            messagebox.showinfo("Başarılı", f"İşlem Tamamlandı!\n\nToplam {unlocked_count} sayfanın koruması kaldırıldı.\nDosya üzerine kaydedildi.")

        except PermissionError:
            self.label_status.configure(text="HATA: Dosya açık!", text_color="red")
            messagebox.showerror("Hata", "Dosya şu an Excel'de açık.\nLütfen dosyayı kapatıp tekrar deneyin.")
        except Exception as e:
            self.label_status.configure(text="Beklenmedik bir hata oluştu.", text_color="red")
            messagebox.showerror("Hata", f"Hata Detayı:\n{str(e)}")

if __name__ == "__main__":
    app = ExcelUnlockerApp()
    app.mainloop()