"""
Isolated Microsoft Word COM conversion worker.
Runs in a dedicated subprocess with a strict parent timeout so Office dialogs
or license prompts can NEVER hang the web server.

Usage:
  python com_worker.py <mode: pdf2docx|doc2pdf> <input_path> <output_path>
"""

import os
import sys


def convert_with_word(mode: str, input_path: str, output_path: str) -> None:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        try:
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass
        try:
            word.Options.ConfirmConversions = False
        except Exception:
            pass

        abs_in = os.path.abspath(input_path)
        abs_out = os.path.abspath(output_path)

        doc = word.Documents.Open(
            FileName=abs_in,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            NoEncodingDialog=True,
        )

        if mode == "pdf2docx":
            # 16 = wdFormatXMLDocument (.docx)
            doc.SaveAs2(FileName=abs_out, FileFormat=16)
        elif mode == "doc2pdf":
            # 17 = wdFormatPDF
            doc.ExportAsFixedFormat(
                OutputFileName=abs_out,
                ExportFormat=17,
                OpenAfterExport=False,
                OptimizeFor=0,  # wdExportOptimizeForPrint
                CreateBookmarks=1,
            )
        else:
            raise ValueError(f"Unsupported mode: {mode}")
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit(SaveChanges=False)
            except Exception:
                pass
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    if len(sys.argv) != 4:
        print("Usage: python com_worker.py <pdf2docx|doc2pdf> <input> <output>", file=sys.stderr)
        sys.exit(2)
    try:
        convert_with_word(sys.argv[1], sys.argv[2], sys.argv[3])
    except Exception as exc:
        print(f"WORD_COM_ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
