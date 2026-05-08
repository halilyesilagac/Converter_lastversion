# Document Converter

Belge donusturucu, bir veya birden fazla dosyayi alip secilen cikti moduna gore ZIP olarak indiren web tabanli bir donusum uygulamasidir. Proje, staj kapsaminda; dosya formatlarini koruyarak PDF, JPG ve XLSX ciktilari uretmek ve ciktilari standart isimlendirme ile teslim etmek icin gelistirildi.

## Neler Yapar

Uygulama su akislari destekler:

- `toPDF`: PDF, DOC, DOCX, JPG, PNG, XLS, XLSX, PPT, PPTX dosyalarini PDF'e cevirir
- `toJPG`: PDF, DOC, DOCX, XLS, XLSX, PPT, PPTX dosyalarini sayfa sayfa JPG'ye cevirir
- `toXLS`: JSON, CSV, HTML/HTM verilerini XLSX dosyasina cevirir

Her islem sonunda sonuclar ZIP olarak indirilir. ZIP icindeki dosyalar `1.pdf`, `2.pdf`, `3.pdf` veya JPG modunda `1.jpg`, `2.jpg`, `3.jpg` seklinde sirali verilir.

## Arayuz Ozellikleri

- 3 sekmeli ana ekran: PDF, XLS ve JPG modlari
- Tema secimi: Corporate, Forest, Sunset
- Surukle-birak dosya yukleme
- Tek veya toplu dosya islemi
- `Parcalara Bol` secenegi ile PDF ciktilarini sayfa sayfa ayirma
- Islem sirasinda progress mesajlari ve otomatik indirme

## Donusum Akisi

### PDF modu
Gelen dosya turune gore uygun donusum yolu secilir ve once PDF uretilir. Ardindan `Parcalara Bol` aciksa PDF sayfalar halinde ayrilir ve ZIP'e eklenir.

### JPG modu
Once dosya PDF'e normalize edilir, sonra PDF sayfalari JPG olarak cikartilir.

### XLS modu
JSON, CSV veya HTML verisi tabloya cevrilir ve XLSX olarak uretilebilir hale getirilir.

## Desteklenen Donusum Yollari

### Gorseller
- JPG/PNG -> PDF
- PDF -> JPG

### Word belgeleri
- DOCX -> PDF icin Microsoft Word COM
- DOC icin LibreOffice fallback
- Gerekirse Word tarafinda hata durumunda yedek yol kullanilir

### Excel dosyalari
- XLS/XLSX -> PDF icin Microsoft Excel COM
- COM tarafinda sorun olursa LibreOffice fallback
- PDF uretildikten sonra JPG modunda ayni akis kullanilir

### PowerPoint sunumlari
- PPT/PPTX -> PDF icin Microsoft PowerPoint COM
- Pywin32 / pythoncom bulunmazsa PowerShell tabanli COM fallback
- O da basarisiz olursa LibreOffice fallback
- Amac, slayttaki metin ve yerlesimi mümkün oldugunca korumaktir

## Teknik Yapi

### Frontend
- Next.js App Router
- React + TypeScript
- `app/page.tsx` uzerinden sekmeli arayuz
- `app/globals.css` ile studio tarzinda tema destekli tasarim

### Backend
- `app/api/convert/route.ts` tum donusum akisini yonetir
- Dosya turune gore uygun helper fonksiyonu secilir
- Gecici dosyalar `os.tmpdir()` altinda olusturulur
- Sonuc ZIP'i `archiver` ile uretilir

### Kullanilan Kutuphaneler
- `pdf-lib` -> PDF olusturma ve sayfa ayirma
- `sharp` -> gorsel isleme
- `xlsx` -> tablo/veri donusumleri
- `archiver` -> ZIP paketleme
- `mammoth` -> Word icerik isleme tarafinda yardimci kullanımlar

### Python Scriptleri
- `scripts/word_to_pdf.py`
- `scripts/excel_to_pdf.py`
- `scripts/ppt_to_pdf.py`
- `scripts/pdf_to_jpg.py`

## Cikti Standartlari

- Her girdi dosyasi icin sirali cikti mantigi kullanilir
- PDF ciktilari gerekiyorsa sayfa sayfa ayrilir
- JPG ciktilari PDF sayfa sirasi ile numaralandirilir
- Desteklenmeyen durumlarda bos PDF olusturulup kullanici akisi kirilmaz

## Neden Bu Mimari?

- Ofis belgelerinde gorunum korunumu onemli oldugu icin Word, Excel ve PowerPoint tarafinda Office COM bazli cozumler kullanildi
- Windows ortaminda COM bagimliligi sorun cikardiginda LibreOffice fallback eklendi
- PowerPoint tarafinda pywin32 eksikligi icin PowerShell COM fallback eklendi
- Kullanici tarafinda tutarli bir indirme deneyimi icin ZIP tabanli tek cikti modeli secildi
- Her format icin ayri mod yerine tek API uzerinden yonetilen bir akış kuruldu

## Kurulum

### Gereksinimler
- Node.js 18+
- Python 3.11+
- Microsoft Office
- LibreOffice
- Windows ortamı

### Node bagimliliklari
```bash
npm install
```

### Python tarafi
PowerPoint, Word ve Excel COM akislari icin genellikle `pywin32` gerekir:

```bash
python -m pip install pywin32
```

## Calistirma

### Gelistirme modu
```bash
npm run dev
```

### Production build
```bash
npm run build
npm start
```

## Dosya Yapisi

```text
document-converter/
├─ app/
│  ├─ api/convert/route.ts
│  ├─ page.tsx
│  ├─ layout.tsx
│  └─ globals.css
├─ scripts/
│  ├─ word_to_pdf.py
│  ├─ excel_to_pdf.py
│  ├─ ppt_to_pdf.py
│  └─ pdf_to_jpg.py
├─ public/
├─ next.config.ts
├─ eslint.config.mjs
├─ postcss.config.mjs
├─ package.json
├─ tsconfig.json
└─ README.md
```

## Bilinen Sinirlar

- Windows disinda COM bazli Office akislari calismaz
- Microsoft Office yüklu degilse Word/Excel/PowerPoint tarafinda fallback'a dusulur
- Cok buyuk sunum ve tablolarin islenmesi daha uzun surebilir
- LibreOffice fallback, bazi dosyalarda font veya yerlesim farki uretebilir
- PowerPoint icin en iyi sonuc Office COM ile alinmistir; fallback'lar uyumluluk icindir

## Son Guncelleme

10 Nisan 2026
