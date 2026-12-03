# 📝 C# Windows Forms Notepad

Modern masaüstü ortamları için geliştirilmiş, olay odaklı mimariye (Event-Driven Architecture) sahip hafif ve işlevsel bir metin düzenleme uygulamasıdır. 

---

## 🛠️ Teknik Özellikler ve Mimari

- **Dinamik UI Yönetimi (State Management):** `SelectionChanged` event tabanlı yapı sayesinde metin seçim durumuna göre araç çubuğu ve menü öğelerinin (`Cut`, `Copy`, `Bing Search`) anlık olarak aktif/pasif (State Binding) yönetimi.
- **İmleç Takibi ve Metin Analitiği:** RichTextBox API entegrasyonu ile imleç konumunun (`Line` ve `Column` index hesaplamaları) anlık olarak durum çubuğuna (`StatusStrip`) yansıtılması.
- **Gelişmiş UX / Kısayol Entegrasyonları:** Sistem kabuğu (`ProcessStartInfo`) entegrasyonu ile seçilen metni doğrudan tarayıcıda arama, dinamik font yönetimi ve harici iletişim kanallarına yönlendirme.
- **Modüler Form Tasarımı:** Kullanıcı deneyimini optimize eden Hakkında, Yardım ve Geri Bildirim diyalog pencereleri.

---

## 💻 Kullanılan Teknolojiler

- **Programlama Dili:** C# (.NET / Windows Forms)
- **IDE:** Visual Studio
- **Sürüm Kontrolü:** Git & GitHub

---

## 📂 Kurulum ve Çalıştırma

1. Projeyi klonlayın:
   ```bash
   git clone [https://github.com/musapkurt25/Not-Defteri.git](https://github.com/musapkurt25/Not-Defteri.git)
