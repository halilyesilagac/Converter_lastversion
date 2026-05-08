#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
PowerPoint dosyalarini PDF'e ceviren script

Bu scriptte .ppt ve .pptx dosyalarini Microsoft PowerPoint kullanarak PDF'e ceviriyorum.
Amaç: sunumun sayfa/slide duzenini bozmadan net bir PDF cikti almak.
"""

import os
import sys
import pythoncom
import win32com.client


def convert_ppt_to_pdf(input_path, output_path):
    """PowerPoint dosyasini PDF'e cevirir."""
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    if not os.path.exists(input_path):
                print(f"HATA: Giris dosyasi bulunamadi: {input_path}", file=sys.stderr)
                return False

    app = None
    presentation = None

    try:
        pythoncom.CoInitialize()

        print("PowerPoint uygulamasi baslatiliyor...", file=sys.stderr)
        app = win32com.client.Dispatch("PowerPoint.Application")
        # PowerPoint uygulamasi gizli moda zorlanamiyor, bu yüzden görünür açıyoruz.
        # Aksi halde COM hata verip dönüşüm fallback'e düşüyor.
        app.Visible = 1
        app.DisplayAlerts = 0

        print(f"Sunum aciliyor: {input_path}", file=sys.stderr)
        # Arka planda ve read-only ac
        presentation = app.Presentations.Open(
            input_path,
            ReadOnly=1,
            Untitled=0,
            WithWindow=0,
        )

        print(f"PDF'e aktariliyor (yüksek kalite): {output_path}", file=sys.stderr)
        # 1) Önce yüksek kalite ExportAsFixedFormat dene
        try:
            presentation.ExportAsFixedFormat(
                Path=output_path,
                FixedFormatType=2,       # ppFixedFormatTypePDF
                Intent=1,                # ppFixedFormatIntentPrint
                FrameSlides=False,
                HandoutOrder=1,
                OutputType=1,            # ppPrintOutputSlides
                PrintHiddenSlides=True,
                PrintRange=None,
                RangeType=1,             # ppPrintAll
                SlideShowName="",
                IncludeDocProperties=True,
                KeepIRMSettings=True,
                DocStructureTags=True,
                BitmapMissingFonts=True,
                UseISO19005_1=False,
                ExternalExporter=None,
            )
        except Exception as export_error:
            # 2) Bazı Office sürümlerinde ExportAsFixedFormat sorunlu olabiliyor
            # Bu durumda klasik SaveAs PDF yoluna düş
            print(f"ExportAsFixedFormat basarisiz, SaveAs denenecek: {export_error}", file=sys.stderr)
            presentation.SaveAs(output_path, 32)  # 32 => ppSaveAsPDF

        print(f"BASARILI: {output_path}")
        return True

    except Exception as e:
        print(f"HATA: {str(e)}", file=sys.stderr)
        import traceback
        traceback.print_exc(file=sys.stderr)
        return False

    finally:
        try:
            if presentation is not None:
                presentation.Close()
        except Exception:
            pass

        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass

        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Kullanim: ppt_to_pdf.py <giris_dosyasi> <cikis_dosyasi>")
        sys.exit(1)

    in_file = sys.argv[1]
    out_file = sys.argv[2]

    ok = convert_ppt_to_pdf(in_file, out_file)
    sys.exit(0 if ok else 1)
