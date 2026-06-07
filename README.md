╔══════════════════════════════════════════════════════════════════════════════════╗
║           AutoNumber — AGS & MEOS TestStand Sequence Numaralandırıcı            ║
║                     Geliştirici: Ahmet Oğuz Mertoğlu  |  v2.2                   ║
╚══════════════════════════════════════════════════════════════════════════════════╝


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  BU ARAÇ NE YAPAR?
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  AutoNumber; NI TestStand ortamında geliştirilen .seq (Sequence) dosyalarındaki
  test adımlarını, belirli bir hiyerarşik numaralandırma standardına göre otomatik
  olarak yeniden düzenleyen bir masaüstü uygulamasıdır.

  Projede iki farklı numaralandırma standardı kullanılmaktadır:

    AGS  → Sabit 8 haneli numara sistemi  (örn: 01000000, 02000000)
    MEOS → Esnek 6-12 haneli numara sistemi (kullanıcı seçer)

  Uygulama, TestStand'ın kendi COM API'sini kullanarak .seq dosyasını doğrudan
  okur ve yazar. Bu sayede dosya yapısı bozulmaz, yorumlar ve değişkenler korunur.
  Orijinal dosyaya hiçbir zaman dokunulmaz; işlem sonucu yeni bir .seq dosyası
  olarak kullanıcının Masaüstüne kaydedilir.


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  HİYERARŞİK NUMARALANDIRMA NASIL ÇALIŞIR?
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  TestStand'da bir .seq dosyası içinde birden fazla Sequence bulunabilir.
  Sequence'lar birbirini çağırabilir (Sequence Call). Bu yapı, iç içe geçmiş
  bir ağaç oluşturur. AutoNumber bu ağacı baştan sona gezer ve her adıma,
  bulunduğu derinliğe göre bir numara atar.

  Numara 2'şer haneli bloklardan oluşur. 8 haneli örnekle:

  ┌─────────────────────────────────────────────────────────────────────────────┐
  │  LEVEL 1  │  MainSequence'taki doğrudan adımlar                             │
  │           │  01 00 00 00  →  [01000000]                                     │
  │           │  02 00 00 00  →  [02000000]                                     │
  ├─────────────────────────────────────────────────────────────────────────────┤
  │  LEVEL 2  │  Bir Sequence Call'un içindeki adımlar                          │
  │           │  02 01 00 00  →  [02010000]   (02'nin 1. alt adımı)             │
  │           │  02 02 00 00  →  [02020000]   (02'nin 2. alt adımı)             │
  ├─────────────────────────────────────────────────────────────────────────────┤
  │  LEVEL 3  │  Level 2'deki bir Sequence Call'un içindeki adımlar             │
  │           │  02 03 01 00  →  [02030100]   (02'nin 3. alt adımının 1. alt)  │
  │           │  02 03 02 00  →  [02030200]                                     │
  ├─────────────────────────────────────────────────────────────────────────────┤
  │  LEVEL 4  │  Level 3'teki bir Sequence Call'un içindeki adımlar             │
  │           │  02 03 05 01  →  [02030501]                                     │
  │           │  02 03 05 02  →  [02030502]                                     │
  └─────────────────────────────────────────────────────────────────────────────┘

  Kural: Her seviyede ilk boş (00) blok doldurulur. Üst seviyenin numarası
  daima korunur. Bu sayede numaraya bakarak o adımın tam olarak hangi
  sequence zincirinde bulunduğu anlaşılabilir.


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  HANGİ ADIMLAR NUMARALANDIRILIR?
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Numaralandırılan adımlar:
    → Result Recording ayarı "Enabled" olan adımlar

  Numaralandırılmayan adımlar (ismine dokunulmaz, atlanır):
    → Result Recording ayarı "Disabled" olan adımlar
    → "Kaplama Öncesi Test" veya "Kaplama Sonrası Test" bloklarına ait adımlar
    → 12.3.1 gibi noktalı teknik isimlere sahip adımlar

  Kaplama bloğu tespiti 3 katmanlı çalışır:
    Katman 1 — Adım adında "kaplama" ifadesi geçiyor mu?
    Katman 2 — Adım başka bir adı taşısa bile, çağırdığı Sequence
               "Kaplama Öncesi/Sonrası Test" mi?
               (Örn: "AlinkV3R Testi" adlı adım "Kaplama Öncesi Test"i
               çağırıyorsa bu adıma da numara konmaz.)
    Katman 3 — Adımın Precondition alanında "kaplama" ifadesi var mı?

  Kaplama bloklarının içeriği numaralandırılır:
    Kaplama Öncesi/Sonrası Test sequence'larının KENDİSİ atlanır,
    ancak o sequence'ın İÇİNDEKİ adımlar bağımsız olarak [01000000]'den
    başlayarak numaralandırılır.


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  KULLANIM
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  1. NI TestStand açık ve lisanslı olmalıdır.

  2. AutoNumber.exe dosyasına çift tıklayın.

  3. Sağ panelden mod seçin:
       AGS  → Hane sayısı otomatik 8'e ayarlanır, değiştirilemez.
       MEOS → Hane sayısı kutusundan 6, 8, 10 veya 12 seçilebilir.

  4. "DOSYAYI SEÇ VE İŞLE" butonuna tıklayın, .seq dosyasını seçin.

  5. İşlem tamamlandığında Masaüstünüze şu formatta bir dosya oluşur:
       KullanıcıAdı_8HANE_20240512_143022.seq

  Sol paneldeki Not Defteri alanı, çalışma notlarınızı saklamak için
  kullanılabilir. "Kaydet" butonuyla notlar Masaüstüne .txt olarak yazılır.


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  TEKNİK GEREKSİNİMLER
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  • NI TestStand (kurulu, lisanslı, açık)
  • 32-bit Python  ←  TestStand COM API'si 32-bit üzerinden çalışır
  • Windows 10 veya üzeri

  EXE derleme komutu (32-bit Python ile çalıştırılmalıdır):

    pip install pyinstaller pillow pywin32
    pyinstaller AutoNumber.spec

  EXE yanında bulunması gereken dosyalar:
    beyes_logo.png  |  aselsan-png-logo.png  |  ni_logo.png  |  beyes_logo.ico


━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  GELİŞTİRİCİ
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Ahmet Oğuz Mertoğlu — Test Sistemleri Mühendisi
  LinkedIn : linkedin.com/in/ahmet-oguz-mertoglu-274aa9224
  E-posta  : oguzmertoglu7@gmail.com

  © 2024 — Tüm hakları saklıdır.
══════════════════════════════════════════════════════════════════════════════════
