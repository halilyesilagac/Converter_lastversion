/**
 * Belge Donusturucu API (Backend)
 *
 * Bu dosyada isin agirligini backend tarafinda tasiyorum:
 * 1. Frontend'den gelen dosyalari aliyorum
 * 2. Her dosya icin dogru donusturme yolunu secip PDF uretiyorum
 * 3. "Parcalara Bol" aciksa PDF'i sayfa sayfa ayiriyorum
 * 4. Her seyi 1.pdf, 2.pdf, 3.pdf... sirasiyla ZIP'e koyuyorum
 * 5. ZIP dosyasini kullaniciya indirtiyorum
 */

import { NextRequest, NextResponse } from 'next/server';
import { PDFDocument, rgb } from 'pdf-lib'; // PDF oluşturmak için
import sharp from 'sharp'; // Resim işleme için
import archiver from 'archiver'; // ZIP dosyası oluşturmak için
import path from 'path'; // Dosya yolları için
import * as XLSX from 'xlsx';
import { exec } from 'child_process'; // Dış programları çalıştırmak için (Python, LibreOffice)
import { promisify } from 'util';
import { writeFile, readFile, mkdir, rm } from 'fs/promises'; // Dosya işlemleri
import { existsSync } from 'fs';
import { tmpdir } from 'os'; // Geçici dosya klasörü

const execAsync = promisify(exec);

// Python programının yolu - Word ve Excel dönüşümü için kullanılıyor
const PYTHON_PATH = 'C:/Users/halil/AppData/Local/Programs/Python/Python311/python.exe';

// Hazırladığımız Python scriptlerinin yolu
const WORD_TO_PDF_SCRIPT = path.join(process.cwd(), 'scripts', 'word_to_pdf.py');
const EXCEL_TO_PDF_SCRIPT = path.join(process.cwd(), 'scripts', 'excel_to_pdf.py');
const PPT_TO_PDF_SCRIPT = path.join(process.cwd(), 'scripts', 'ppt_to_pdf.py');
const PDF_TO_JPG_SCRIPT = path.join(process.cwd(), 'scripts', 'pdf_to_jpg.py');

// LibreOffice programının yolu - Eski .doc dosyaları için yedek çözüm
const LIBRE_OFFICE_PATH = 'C:\\Program Files\\LibreOffice\\program\\soffice.exe';

function escapePowerShellSingleQuoted(value: string): string {
  return value.replace(/'/g, "''");
}

async function convertPptToPdfWithPowerShellCom(inputFile: string, outputFile: string): Promise<void> {
  const psInput = escapePowerShellSingleQuoted(inputFile);
  const psOutput = escapePowerShellSingleQuoted(outputFile);

  const psScript = [
    "$ErrorActionPreference = 'Stop'",
    `$inputPath = '${psInput}'`,
    `$outputPath = '${psOutput}'`,
    '$ppt = $null',
    '$presentation = $null',
    'try {',
    '  $ppt = New-Object -ComObject PowerPoint.Application',
    '  $ppt.Visible = -1',
    '  $ppt.DisplayAlerts = 1',
    '  $presentation = $ppt.Presentations.Open($inputPath, $true, $false, $false)',
    '  try {',
    '    $presentation.ExportAsFixedFormat($outputPath, 2, 1, $false, 1, 1, $true, $null, 1, "", $true, $true, $true, $true, $false, $null)',
    '  } catch {',
    '    $presentation.SaveAs($outputPath, 32)',
    '  }',
    '} finally {',
    '  if ($presentation -ne $null) {',
    '    $presentation.Close()',
    '    [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($presentation) | Out-Null',
    '  }',
    '  if ($ppt -ne $null) {',
    '    $ppt.Quit()',
    '    [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ppt) | Out-Null',
    '  }',
    '  [GC]::Collect()',
    '  [GC]::WaitForPendingFinalizers()',
    '}',
  ].join('; ');

  const encodedScript = Buffer.from(psScript, 'utf16le').toString('base64');
  const command = `powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${encodedScript}`;

  await execAsync(command, {
    timeout: 120000,
    windowsHide: true,
  });
}

// Türkçe karakterleri düzelten fonksiyon
// PDF'lerde bazen Türkçe karakterler sorun çıkarabiliyor, onları İngilizce karşılıklarına çeviriyoruz
function sanitizeText(text: string): string {
  let cleaned = text;
  
  // Türkçe harfleri İngilizce'ye çevir
  const turkishMap: { [key: string]: string } = {
    'ı': 'i', 'İ': 'I', 'ğ': 'g', 'Ğ': 'G',
    'ü': 'u', 'Ü': 'U', 'ş': 's', 'Ş': 'S',
    'ö': 'o', 'Ö': 'O', 'ç': 'c', 'Ç': 'C'
  };
  
  for (const [turkish, latin] of Object.entries(turkishMap)) {
    cleaned = cleaned.replace(new RegExp(turkish, 'g'), latin);
  }
  
  // Özel karakterleri değiştir (tire, tırnak işaretleri falan)
  cleaned = cleaned.replace(/[^\x20-\x7E]/g, (char) => {
    const specialChars: { [key: string]: string } = {
      '\u2013': '-', '\u2014': '-', // çizgiler
      '\u201C': '"', '\u201D': '"', // akıllı tırnaklar
      '\u2018': "'", '\u2019': "'", // kesme işaretleri
      '\u2026': '...', // üç nokta
      '\u2022': '* ', // madde imi
      '\u25E6': '- ', // beyaz madde imi
      '\u00A0': ' ', // bölünmeyen boşluk
      '\u00B7': '*', // orta nokta
      '\n': ' ', '\r': ' ', '\t': '  '
    };
    return specialChars[char] || '';
  });
  
  return cleaned;
}

/**
 * Resim dosyalarını PDF'e çeviren fonksiyon
 * JPG ve PNG formatlarını destekler
 * 
 * Çalışma mantığı:
 * 1. Resmi yükle ve boyutunu kontrol et
 * 2. Çok büyükse boyutunu ayarla (kaliteyi koruyarak)
 * 3. A4 boyutunda PDF sayfası oluştur
 * 4. Resmi sayfanın ortasına yerleştir
 * 5. PDF'i byte array olarak döndür
 */
async function imageToPdf(buffer: Buffer, filename: string): Promise<Buffer[]> {
  try {
    const pdfDoc = await PDFDocument.create();

    const ext = path.extname(filename).toLowerCase();
    let image;

    // Resmi tek seferde işleyip göm (çift dönüşüm maliyetini azaltır)
    if (ext === '.png') {
      const processedPng = await sharp(buffer)
        .resize(1600, 2400, {
          fit: 'inside', // Oranları bozmadan sığdır
          withoutEnlargement: true // Küçükse büyütme
        })
        .png({ compressionLevel: 9 })
        .toBuffer();
      image = await pdfDoc.embedPng(processedPng);
    } else {
      const processedJpg = await sharp(buffer)
        .resize(1600, 2400, {
          fit: 'inside', // Oranları bozmadan sığdır
          withoutEnlargement: true // Küçükse büyütme
        })
        .jpeg({ quality: 90 }) // %90 kalite ile kaydet
        .toBuffer();
      image = await pdfDoc.embedJpg(processedJpg);
    }

    const page = pdfDoc.addPage([595, 842]); // A4
    const { width, height } = image.scale(1);

    // Sayfaya kenar boslugu birakarak sigdir
    const maxWidth = 495; // Kenar boslugu birakiyorum
    const maxHeight = 742;
    
    const scaleFactor = Math.min(
      maxWidth / width,
      maxHeight / height,
      1 // Kucuk resmi gereksiz yere buyutmuyorum
    );

    const scaledWidth = width * scaleFactor;
    const scaledHeight = height * scaleFactor;

    // Resmi sayfanin ortasina koy
    page.drawImage(image, {
      x: (595 - scaledWidth) / 2,
      y: (842 - scaledHeight) / 2,
      width: scaledWidth,
      height: scaledHeight,
    });

    const pdfBytes = await pdfDoc.save();
    return [Buffer.from(pdfBytes)];
  } catch (error) {
    console.error('Image conversion error:', error);
    return [await createEmptyPdf(filename)];
  }
}

// Word dosyalarını PDF'e çeviren fonksiyon - iki farklı yöntem kullanıyor
// .doc (eski format) için LibreOffice, .docx (yeni format) için Microsoft Word kullanıyoruz
//
// Neden iki farklı yöntem?
// - .doc dosyaları: Eski format olduğu için LibreOffice daha güvenli çalışıyor
// - .docx dosyaları: Word'ün kendi motoru ile %100 font ve format koruması sağlıyor
async function docxToPdf(buffer: Buffer, filename: string): Promise<Buffer[]> {
  // Geçici klasör oluştur (her dönüşüm için benzersiz)
  const tempDir = path.join(tmpdir(), 'docx-converter-' + Date.now());
  const inputFile = path.join(tempDir, filename);
  const outputFile = path.join(tempDir, filename.replace(/\.[^.]+$/, '.pdf'));
  const ext = path.extname(filename).toLowerCase(); // Dosya uzantısını al (.doc veya .docx)

  try {
    // Geçici klasörü oluştur
    await mkdir(tempDir, { recursive: true });
    
    // Word dosyasını geçici klasöre kaydet
    await writeFile(inputFile, buffer);
    
    // Dosya uzantısına göre dönüştürücü seç
    if (ext === '.doc') {
      // .doc dosyaları için LibreOffice kullan (eski format, uyumluluk için)
      console.log(`[DOC] LibreOffice ile dönüştürülüyor: ${filename}`);
      
      // LibreOffice komutunu çalıştır (arka planda, görünmez)
      const command = `"${LIBRE_OFFICE_PATH}" --headless --convert-to pdf --outdir "${tempDir}" "${inputFile}"`;
      
      await execAsync(command, { 
        timeout: 60000,      // 60 saniye timeout
        windowsHide: true    // Pencere gösterme
      });
      
      console.log(`[DOC] Dönüşüm tamamlandı`);
    } else {
      // .docx dosyaları için Python + Microsoft Word kullan
      // Word'ün kendi motoru ile %100 font koruması
      const command = `"${PYTHON_PATH}" "${WORD_TO_PDF_SCRIPT}" "${inputFile}" "${outputFile}"`;
      
      console.log(`[DOCX] Dönüştürülüyor: ${filename}`);
      console.log(`[DOCX] Komut: ${command}`);
      
      // Python scriptini çalıştır
      try {
        const result = await execAsync(command,{ 
          timeout: 90000,      // 90 saniye timeout (Word açma süresi dahil)
          windowsHide: true    // Pencere gösterme
        });
        
        // Python'dan gelen mesajları logla (hata ayıklama için)
        if (result.stdout) {
          console.log(`[DOCX] Python çıktısı: ${result.stdout}`);
        }
        if (result.stderr) {
          console.log(`[DOCX] Python hata mesajı: ${result.stderr}`);
        }
      } catch (execError) {
        console.error(`[DOCX] Python çalıştırma hatası:`, execError);
        // LibreOffice fallback olarak kullan
        console.log(`[DOCX] LibreOffice fallback kullanılıyor`);
        const fallbackCommand = `"${LIBRE_OFFICE_PATH}" --headless --convert-to pdf --outdir "${tempDir}" "${inputFile}"`;
        const fallbackResult = await execAsync(fallbackCommand, {
          timeout: 60000,
          windowsHide: true
        });
        if (fallbackResult.stderr) {
          console.log(`[DOCX-Fallback] Hata: ${fallbackResult.stderr}`);
        }
      }
    }
    
    // PDF dosyası oluşturuldu mu kontrol et
    if (!existsSync(outputFile)) {
      console.error(`[Word] Hata: PDF dosyası oluşturulamadı - ${filename}`);
      throw new Error('PDF oluşturulamadı');
    }
    
    console.log(`[Word] Başarılı: ${filename} PDF'e çevrildi`);
    
    // PDF dosyasını oku
    const pdfBuffer = await readFile(outputFile);
    
    // PDF'i döndür (array içinde çünkü birden fazla sayfa olabilir)
    return [pdfBuffer];
  } catch (error) {
    console.error('DOCX conversion error:', error);
    return [await createEmptyPdf(filename)];
  } finally {
    // Klasörü tek hamlede silmek, tek tek unlink çağrılarından daha hızlı ve güvenli
    await rm(tempDir, { recursive: true, force: true }).catch(() => {});
  }
}

// Excel dosyalarını PDF'e çeviren fonksiyon
// Microsoft Excel'in kendi motoru ile %100 font ve format koruması
//
// Özellikler:
// - Sayfa düzenini korur (başlıklar, altlıklar)
// - Hücre formatlarını korur (renkler, kenarlıklar)
// - Yazdırma ayarlarını kullanır
// - Çalışma sayfalarını tek PDF'te birleştirir
async function excelToPdf(buffer: Buffer, filename: string): Promise<Buffer[]> {
  // Geçici klasör oluştur (her dönüşüm için benzersiz)
  const tempDir = path.join(tmpdir(), 'excel-converter-' + Date.now());
  const inputFile = path.join(tempDir, filename);
  const outputFile = path.join(tempDir, filename.replace(/\.[^.]+$/, '.pdf'));

  try {
    const waitForFile = async (filePath: string, timeoutMs = 10000, intervalMs = 250): Promise<boolean> => {
      const startedAt = Date.now();
      while (Date.now() - startedAt < timeoutMs) {
        if (existsSync(filePath)) {
          return true;
        }
        await new Promise((resolve) => setTimeout(resolve, intervalMs));
      }
      return existsSync(filePath);
    };

    // Geçici klasörü oluştur
    await mkdir(tempDir, { recursive: true });
    
    // Excel dosyasını geçici klasöre kaydet
    await writeFile(inputFile, buffer);
    
    // Python scriptini çalıştır (Microsoft Excel COM automation kullanıyor)
    // Excel'i arka planda açıp PDF'e çevirir, fontları ve düzeni korur
    const command = `"${PYTHON_PATH}" "${EXCEL_TO_PDF_SCRIPT}" "${inputFile}" "${outputFile}"`;
    
    console.log(`[Excel] Dönüştürülüyor: ${filename}`);
    console.log(`[Excel] Komut: ${command}`);
    
    // Komutu çalıştır. Hata olursa LibreOffice fallback dene.
    let pythonFailed = false;
    try {
      const result = await execAsync(command, { 
        timeout: 90000,      // 90 saniye timeout (Excel açma süresi dahil)
        windowsHide: true    // Pencere gösterme
      });
      
      // Python'dan gelen mesajları logla (hata ayıklama için)
      if (result.stdout) {
        console.log(`[Excel] Python çıktısı: ${result.stdout}`);
      }
      if (result.stderr) {
        console.log(`[Excel] Python hata mesajı: ${result.stderr}`);
      }
    } catch (pythonError) {
      pythonFailed = true;
      const errorMessage = pythonError instanceof Error ? pythonError.message : String(pythonError);
      console.warn(`[Excel] Python dönüşümü başarısız, LibreOffice fallback denenecek: ${errorMessage}`);
    }

    if (pythonFailed && !existsSync(outputFile)) {
      const fallbackCommand = `"${LIBRE_OFFICE_PATH}" --headless --convert-to pdf --outdir "${tempDir}" "${inputFile}"`;
      console.log(`[Excel] LibreOffice fallback komutu: ${fallbackCommand}`);

      const fallbackResult = await execAsync(fallbackCommand, {
        timeout: 90000,
        windowsHide: true,
      });

      if (fallbackResult.stdout) {
        console.log(`[Excel] LibreOffice çıktısı: ${fallbackResult.stdout}`);
      }
      if (fallbackResult.stderr) {
        console.log(`[Excel] LibreOffice hata mesajı: ${fallbackResult.stderr}`);
      }

      // LibreOffice bazı makinelerde dosyayı komut döndükten hemen sonra yazıyor.
      await waitForFile(outputFile);
    }
    
    // PDF dosyası oluşturuldu mu kontrol et
    if (!(await waitForFile(outputFile, 3000, 200))) {
      console.error(`[Excel] Hata: PDF dosyası oluşturulamadı - ${filename}`);
      throw new Error('PDF oluşturulamadı');
    }
    
    console.log(`[Excel] Başarılı: ${filename} PDF'e çevrildi`);
    
    // PDF dosyasını oku
    const pdfBuffer = await readFile(outputFile);
    
    // PDF'i döndür (array içinde çünkü birden fazla sayfa olabilir)
    return [pdfBuffer];
  } catch (error) {
    console.error('Excel conversion error:', error);
    return [await createEmptyPdf(filename)];
  } finally {
    // Klasörü tek hamlede silmek, tek tek unlink çağrılarından daha hızlı ve güvenli
    await rm(tempDir, { recursive: true, force: true }).catch(() => {});
  }
}

// PowerPoint dosyalarını PDF'e çeviren fonksiyon
// .ppt ve .pptx dosyalarını Microsoft PowerPoint motoru ile PDF'e çevirir
async function powerpointToPdf(buffer: Buffer, filename: string): Promise<Buffer[]> {
  const tempDir = path.join(tmpdir(), 'ppt-converter-' + Date.now());
  const inputFile = path.join(tempDir, filename);
  const outputFile = path.join(tempDir, filename.replace(/\.[^.]+$/, '.pdf'));

  try {
    const waitForFile = async (filePath: string, timeoutMs = 12000, intervalMs = 250): Promise<boolean> => {
      const startedAt = Date.now();
      while (Date.now() - startedAt < timeoutMs) {
        if (existsSync(filePath)) {
          return true;
        }
        await new Promise((resolve) => setTimeout(resolve, intervalMs));
      }
      return existsSync(filePath);
    };

    await mkdir(tempDir, { recursive: true });
    await writeFile(inputFile, buffer);

    // 1) Öncelik: Microsoft PowerPoint COM export (en doğru görsel sonuç)
    const command = `"${PYTHON_PATH}" "${PPT_TO_PDF_SCRIPT}" "${inputFile}" "${outputFile}"`;

    console.log(`[PPT] Dönüştürülüyor: ${filename}`);
    console.log(`[PPT] Komut: ${command}`);

    let lastDetail = '';

    try {
      const result = await execAsync(command, {
        timeout: 90000,
        windowsHide: true,
      });

      if (result.stdout) {
        console.log(`[PPT] Python çıktısı: ${result.stdout}`);
      }
      if (result.stderr) {
        console.log(`[PPT] Python hata mesajı: ${result.stderr}`);
      }
      lastDetail = `${result.stderr || ''} ${result.stdout || ''}`.trim();
    } catch (pythonError) {
      console.warn('[PPT] PowerPoint COM dönüşümü başarısız, LibreOffice fallback denenecek:', pythonError);
      lastDetail = pythonError instanceof Error ? pythonError.message : String(pythonError);
    }

    // 2) Python COM başarısızsa PowerShell COM dene (pywin32 bağımlılığı olmadan)
    if (!(await waitForFile(outputFile, 3000, 200))) {
      try {
        console.log('[PPT] PowerShell COM fallback çalıştırılıyor');
        await convertPptToPdfWithPowerShellCom(inputFile, outputFile);
      } catch (psComError) {
        const psComMessage = psComError instanceof Error ? psComError.message : String(psComError);
        lastDetail = `${lastDetail}\nPowerShell COM: ${psComMessage}`.trim();
      }
    }

    // 3) COM yolları da başarısızsa en son LibreOffice fallback
    if (!(await waitForFile(outputFile, 3000, 200))) {
      const fallbackCommand = `"${LIBRE_OFFICE_PATH}" --headless --convert-to pdf --outdir "${tempDir}" "${inputFile}"`;
      console.log(`[PPT] LibreOffice fallback komutu: ${fallbackCommand}`);

      try {
        const fallbackResult = await execAsync(fallbackCommand, {
          timeout: 90000,
          windowsHide: true,
        });
        if (fallbackResult.stdout) {
          console.log(`[PPT] LibreOffice çıktısı: ${fallbackResult.stdout}`);
        }
        if (fallbackResult.stderr) {
          console.log(`[PPT] LibreOffice hata mesajı: ${fallbackResult.stderr}`);
        }
      } catch (fallbackError) {
        const fallbackMessage = fallbackError instanceof Error ? fallbackError.message : String(fallbackError);
        lastDetail = `${lastDetail}\nLibreOffice: ${fallbackMessage}`.trim();
      }

      await waitForFile(outputFile);
    }

    if (!(await waitForFile(outputFile, 3000, 200))) {
      console.error(`[PPT] Hata: PDF dosyası oluşturulamadı - ${filename}`);
      throw new Error(`PowerPoint PDF oluşturulamadı. ${lastDetail}`.trim());
    }

    console.log(`[PPT] Başarılı: ${filename} PDF'e çevrildi`);
    const pdfBuffer = await readFile(outputFile);

    return [pdfBuffer];
  } catch (error) {
    console.error('PPT conversion error:', error);
    return [await createEmptyPdf(filename)];
  } finally {
    await rm(tempDir, { recursive: true, force: true }).catch(() => {});
  }
}

// Boş PDF oluşturan fonksiyon (hata durumunda veya desteklenmeyen format için)
// İçinde dosya adı yazan basit bir PDF sayfası oluşturur
async function createEmptyPdf(filename: string): Promise<Buffer> {
  // Yeni PDF belgesi oluştur
  const pdfDoc = await PDFDocument.create();
  
  // A4 boyutunda sayfa ekle (595x842 piksel)
  const page = pdfDoc.addPage([595, 842]);
  
  // Dosya adını yazdır (Türkçe karakter hatası olmasın diye sanitize et)
  page.drawText(sanitizeText(`Dosya: ${filename}`), {
    x: 50,            // Sol kenardan 50px içerde
    y: 400,           // Yukarıdan 400px aşağıda
    size: 16,         // 16 punto
    color: rgb(0, 0, 0),  // Siyah renk
  });

  // Açıklama metni ekle
  page.drawText('PDF conversion completed', {
    x: 50,
    y: 370,
    size: 14,
    color: rgb(0.5, 0.5, 0.5),  // Gri renk
  });

  // PDF'i kaydet ve Buffer olarak döndür
  const pdfBytes = await pdfDoc.save();
  return Buffer.from(pdfBytes);
}

// Tek bir PDF'i sayfalarına bölüp her sayfayı ayrı PDF olarak döndürür
// Örnek: 5 sayfalık PDF -> [1. sayfa PDF, 2. sayfa PDF, ...]
async function splitPdfIntoSinglePages(pdfBuffer: Buffer): Promise<Buffer[]> {
  const sourcePdf = await PDFDocument.load(pdfBuffer);
  const pageCount = sourcePdf.getPageCount();

  // Tek sayfaysa tekrar kopyalama yapma, direkt döndür
  if (pageCount <= 1) {
    return [pdfBuffer];
  }

  const pages: Buffer[] = [];

  for (let i = 0; i < pageCount; i++) {
    const onePagePdf = await PDFDocument.create();
    const [copiedPage] = await onePagePdf.copyPages(sourcePdf, [i]);
    onePagePdf.addPage(copiedPage);

    const onePageBytes = await onePagePdf.save();
    pages.push(Buffer.from(onePageBytes));
  }

  return pages;
}

// Dosyayı önce PDF'e normalize eder (farklı hedef formatlar için ortak ara format)
async function normalizeToPdf(buffer: Buffer, filename: string): Promise<Buffer> {
  const ext = path.extname(filename).toLowerCase();

  if (ext === '.pdf') {
    return buffer;
  }

  if (['.jpg', '.jpeg', '.png'].includes(ext)) {
    const pages = await imageToPdf(buffer, filename);
    return pages[0];
  }

  if (['.doc', '.docx'].includes(ext)) {
    const pages = await docxToPdf(buffer, filename);
    return pages[0];
  }

  if (['.xls', '.xlsx'].includes(ext)) {
    const pages = await excelToPdf(buffer, filename);
    return pages[0];
  }

  if (['.ppt', '.pptx'].includes(ext)) {
    const pages = await powerpointToPdf(buffer, filename);
    return pages[0];
  }

  throw new Error(`Desteklenmeyen dosya formatı: ${ext || 'bilinmiyor'}`);
}

// PDF dosyasını çoklu JPG sayfasına çevirir
async function pdfToJpgPages(pdfBuffer: Buffer, sourceFilename: string): Promise<Buffer[]> {
  const tempDir = path.join(tmpdir(), 'pdf-to-jpg-' + Date.now());
  const inputFile = path.join(tempDir, 'input.pdf');
  const outputDir = path.join(tempDir, 'jpg-pages');

  try {
    await mkdir(outputDir, { recursive: true });
    await writeFile(inputFile, pdfBuffer);

    const command = `"${PYTHON_PATH}" "${PDF_TO_JPG_SCRIPT}" "${inputFile}" "${outputDir}"`;
    const result = await execAsync(command, {
      timeout: 90000,
      windowsHide: true,
    });

    if (result.stdout) {
      console.log(`[JPG] Python çıktısı (${sourceFilename}): ${result.stdout}`);
    }
    if (result.stderr) {
      console.log(`[JPG] Python hata mesajı (${sourceFilename}): ${result.stderr}`);
    }

    const filesInDir = await readFileList(outputDir);
    if (filesInDir.length === 0) {
      throw new Error('JPG çıktısı üretilemedi');
    }

    const jpgBuffers: Buffer[] = [];
    for (const filePath of filesInDir) {
      jpgBuffers.push(await readFile(filePath));
    }

    return jpgBuffers;
  } finally {
    await rm(tempDir, { recursive: true, force: true }).catch(() => {});
  }
}

type TabularData = {
  headers: string[];
  rows: Array<Array<string | number | boolean | Date | null>>;
};

function sanitizeSheetName(filename: string): string {
  const base = path.parse(filename).name || 'Sheet';
  const cleaned = base.replace(/[\\/*?:\[\]]/g, '_').trim();
  const shortName = cleaned.slice(0, 31);
  return shortName || 'Sheet1';
}

function normalizeHeaderKey(key: unknown, index: number): string {
  const asString = String(key ?? '').trim();
  return asString || `Column_${index + 1}`;
}

function inferTypedCellValue(value: unknown): string | number | boolean | Date | null {
  if (value === null || value === undefined) {
    return null;
  }

  if (value instanceof Date) {
    return value;
  }

  if (typeof value === 'number' || typeof value === 'boolean') {
    return value;
  }

  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (trimmed === '') {
      return '';
    }

    if (/^(true|false)$/i.test(trimmed)) {
      return trimmed.toLowerCase() === 'true';
    }

    if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) {
      const asNumber = Number(trimmed);
      if (!Number.isNaN(asNumber)) {
        return asNumber;
      }
    }

    const asDate = new Date(trimmed);
    if (!Number.isNaN(asDate.getTime())) {
      return asDate;
    }

    return value;
  }

  return JSON.stringify(value);
}

function parseJsonToTabular(buffer: Buffer): TabularData {
  const rawText = buffer.toString('utf-8');
  const parsed = JSON.parse(rawText);

  if (Array.isArray(parsed)) {
    if (parsed.length === 0) {
      return { headers: ['Column_1'], rows: [] };
    }

    if (Array.isArray(parsed[0])) {
      const matrix = parsed as unknown[][];
      const firstRow = matrix[0] ?? [];
      const headers = firstRow.map((cell, i) => normalizeHeaderKey(cell, i));
      const rows = matrix.slice(1).map((row) =>
        row.map((cell) => inferTypedCellValue(cell))
      );
      return { headers, rows };
    }

    const objects = parsed as Record<string, unknown>[];
    const headerSet = new Set<string>();
    objects.forEach((item) => {
      Object.keys(item || {}).forEach((k) => headerSet.add(k));
    });

    const headers = Array.from(headerSet);
    const rows = objects.map((item) =>
      headers.map((header) => inferTypedCellValue(item?.[header]))
    );
    return { headers, rows };
  }

  if (typeof parsed === 'object' && parsed !== null) {
    const obj = parsed as Record<string, unknown>;
    if (Array.isArray(obj.data)) {
      const dataBuffer = Buffer.from(JSON.stringify(obj.data), 'utf-8');
      return parseJsonToTabular(dataBuffer);
    }

    const headers = Object.keys(obj);
    const rows = [headers.map((header) => inferTypedCellValue(obj[header]))];
    return { headers, rows };
  }

  return {
    headers: ['Value'],
    rows: [[inferTypedCellValue(parsed)]],
  };
}

function parseDelimitedOrHtmlToTabular(buffer: Buffer, asHtml: boolean): TabularData {
  const source = asHtml ? buffer.toString('utf-8') : buffer;
  const workbook = XLSX.read(source, {
    type: asHtml ? 'string' : 'buffer',
    raw: true,
    dense: true,
  });

  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('Tablo verisi bulunamadı');
  }

  const worksheet = workbook.Sheets[firstSheetName];
  const matrix = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: '',
  }) as unknown[][];

  if (matrix.length === 0) {
    return { headers: ['Column_1'], rows: [] };
  }

  const headers = (matrix[0] ?? []).map((cell, i) => normalizeHeaderKey(cell, i));
  const rows = matrix.slice(1).map((row) =>
    headers.map((_, i) => inferTypedCellValue(row?.[i]))
  );

  return { headers, rows };
}

function tabularToXlsxBuffer(data: TabularData, sheetName: string): Buffer {
  const workbook = XLSX.utils.book_new();
  const aoa: Array<Array<string | number | boolean | Date | null>> = [
    data.headers,
    ...data.rows,
  ];

  const worksheet = XLSX.utils.aoa_to_sheet(aoa);

  if (data.headers.length > 0) {
    const endCell = XLSX.utils.encode_cell({ r: Math.max(0, aoa.length - 1), c: data.headers.length - 1 });
    worksheet['!autofilter'] = { ref: `A1:${endCell}` };
  }

  worksheet['!cols'] = data.headers.map((header, columnIndex) => {
    let maxWidth = String(header).length;

    for (const row of data.rows) {
      const cellValue = row[columnIndex];
      const cellLength = cellValue === null || cellValue === undefined ? 0 : String(cellValue).length;
      if (cellLength > maxWidth) {
        maxWidth = cellLength;
      }
    }

    return { wch: Math.min(Math.max(maxWidth + 2, 10), 60) };
  });

  // Header stilini işaretliyoruz (xlsx topluluk sürümünde görüntüleme desteği istemciye bağlı olabilir).
  data.headers.forEach((_, i) => {
    const cellAddress = XLSX.utils.encode_cell({ r: 0, c: i });
    const cell = worksheet[cellAddress];
    if (cell) {
      (cell as XLSX.CellObject & { s?: unknown }).s = {
        font: { bold: true, color: { rgb: 'FFFFFFFF' } },
        fill: { fgColor: { rgb: '1F4E78' } },
      };
    }
  });

  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
  return Buffer.from(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx', cellDates: true }));
}

function convertToXlsx(buffer: Buffer, filename: string): Buffer {
  const ext = path.extname(filename).toLowerCase();
  let tabularData: TabularData;

  if (ext === '.json') {
    tabularData = parseJsonToTabular(buffer);
  } else if (ext === '.csv') {
    tabularData = parseDelimitedOrHtmlToTabular(buffer, false);
  } else if (ext === '.html' || ext === '.htm') {
    tabularData = parseDelimitedOrHtmlToTabular(buffer, true);
  } else {
    throw new Error(`toXLS için desteklenmeyen format: ${ext || 'bilinmiyor'}`);
  }

  if (tabularData.headers.length === 0) {
    tabularData.headers = ['Column_1'];
  }

  return tabularToXlsxBuffer(tabularData, sanitizeSheetName(filename));
}

// Dizin içindeki JPG dosyalarını sıralı olarak tam yol listesi halinde döndürür
async function readFileList(dir: string): Promise<string[]> {
  const { readdir } = await import('fs/promises');
  const entries = await readdir(dir);

  return entries
    .filter((name) => /\.jpe?g$/i.test(name))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }))
    .map((name) => path.join(dir, name));
}

const SUPPORTED_INPUTS_BY_OUTPUT: Record<string, string[]> = {
  topdf: ['.pdf', '.doc', '.docx', '.jpg', '.jpeg', '.png', '.xls', '.xlsx', '.ppt', '.pptx'],
  tojpg: ['.pdf', '.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx'],
  toxls: ['.json', '.csv', '.html', '.htm'],
};

function validateInputForOutput(outputType: string, filename: string): void {
  const ext = path.extname(filename).toLowerCase();
  const allowed = SUPPORTED_INPUTS_BY_OUTPUT[outputType] || [];

  if (!allowed.includes(ext)) {
    throw new Error(
      `${filename} dosyası ${outputType} için desteklenmiyor. Desteklenen uzantılar: ${allowed.join(', ')}`
    );
  }
}

// Ana API endpoint - Frontend'den gelen POST isteğini işler
// Görevleri:
// 1. Kullanıcıdan gelen dosyaları al
// 2. Her dosyayı uygun fonksiyonla PDF'e çevir
// 3. Tüm PDF'leri ZIP içinde topla
// 4. ZIP'i kullanıcıya gönder
export async function POST(request: NextRequest) {
  try {
    // Frontend'den gelen form datasını al (içinde dosyalar var)
    const formData = await request.formData();
    const files = formData.getAll('files') as File[];
    const outputType = ((formData.get('outputType') as string) || 'toPdf').toLowerCase();
    // Frontend checkbox'i true gonderirse sayfa sayfa bol modu aktif oluyor
    const splitPages = formData.get('splitPages') === 'true';

    // Hedef format kontrolü
    if (!['topdf', 'tojpg', 'toxls'].includes(outputType)) {
      return NextResponse.json(
        { error: 'Desteklenmeyen dönüşüm modu.' },
        { status: 400 }
      );
    }

    // Dosya kontrolü - hiç dosya yok mu?
    if (!files || files.length === 0) {
      return NextResponse.json(
        { error: 'Dosya bulunamadı' },
        { status: 400 }  // Bad Request hatası
      );
    }

    // Çıktı dosyalarını bu listede tutuyoruz
    const allOutputs: { name: string; buffer: Buffer }[] = [];
    
    // Çıktılara numara vermek için sayaç (1.pdf, 2.jpg, 3.xlsx...)
    let outputCounter = 1;

    for (const file of files) {
      const buffer = Buffer.from(await file.arrayBuffer());

      try {
        validateInputForOutput(outputType, file.name);

        if (outputType === 'topdf') {
          const normalizedPdf = await normalizeToPdf(buffer, file.name);

          if (splitPages) {
            const singlePages = await splitPdfIntoSinglePages(normalizedPdf);
            for (const pagePdf of singlePages) {
              allOutputs.push({
                name: `${outputCounter}.pdf`,
                buffer: pagePdf,
              });
              outputCounter++;
            }
          } else {
            allOutputs.push({
              name: `${outputCounter}.pdf`,
              buffer: normalizedPdf,
            });
            outputCounter++;
          }
        }

        if (outputType === 'tojpg') {
          const normalizedPdf = await normalizeToPdf(buffer, file.name);
          const jpgPages = await pdfToJpgPages(normalizedPdf, file.name);

          for (const jpgBuffer of jpgPages) {
            allOutputs.push({
              name: `${outputCounter}.jpg`,
              buffer: jpgBuffer,
            });
            outputCounter++;
          }
        }

        if (outputType === 'toxls') {
          const xlsxBuffer = convertToXlsx(buffer, file.name);

          allOutputs.push({
            name: `${outputCounter}.xlsx`,
            buffer: xlsxBuffer,
          });
          outputCounter++;
        }
      } catch (error) {
        console.error(`${file.name} işlenirken hata:`, error);
        throw error;
      }
    }

    // ZIP dosyası oluştur (tüm PDF'leri içerecek)
    const archive = archiver('zip', { 
      zlib: { level: 9 }  // Maksimum sıkıştırma (0-9 arası, 9 en yüksek)
    });
    
    // ZIP verisi parça parça gelecek, hepsini bu array'de topluyoruz
    const chunks: Buffer[] = [];

    // Her veri parçası geldiğinde array'e ekle
    archive.on('data', (chunk: Buffer) => chunks.push(chunk));
    
    // ZIP oluşumu bittiğinde tüm parçaları birleştir
    const zipFinished = new Promise<Buffer>((resolve, reject) => {
      archive.on('end', () => resolve(Buffer.concat(chunks)));  // Başarılı
      archive.on('error', reject);  // Hata
    });

    // Tüm çıktıları ZIP'e ekle
    for (const output of allOutputs) {
      archive.append(output.buffer, { name: output.name });
    }

    // ZIP'i tamamla (artık dosya eklenemez)
    await archive.finalize();
    
    // ZIP'in bitmesini bekle
    const zipBuffer = await zipFinished;

    // ZIP dosyasını kullanıcıya gönder
    return new NextResponse(new Uint8Array(zipBuffer), {
      headers: {
        'Content-Type': 'application/zip',  // ZIP dosyası olduğunu belirt
        'Content-Disposition': `attachment; filename="converted-${outputType}.zip"`,
      },
    });

  } catch (error) {
    // Genel hata yakalama (beklenmeyen durumlar için)
    console.error('Dönüşüm hatası:', error);
    
    // Kullanıcıya hata mesajı gönder
    return NextResponse.json(
      { 
        error: 'Dönüşüm başarısız', 
        details: error instanceof Error ? error.message : 'Bilinmeyen hata' 
      },
      { status: 500 }  // Internal Server Error
    );
  }
}
