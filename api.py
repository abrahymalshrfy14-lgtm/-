"""
واجهة API لـ pywebview - مطابقة لـ v52
كل الدوال التي تحتاجها الواجهة
"""
import os
import json
import io
import base64
import shutil
import zipfile
from datetime import datetime

import database as db
from database import (load_data, save_data, ensure_tables, get_db_info,
                      export_mdb_to_sqlite, MDB_FILE, SQLITE_FILE, JSON_FILE, BASE,
                      do_backup, list_backups, do_restore_zip)


class Api:
    """واجهة API الكاملة لـ pywebview - مطابقة لـ v52"""

    def __init__(self):
        db.ensure_tables()

    # ===================== بيانات عامة =====================
    def get_data(self):
        return db.load_data()

    def save_data(self, data):
        ok = db.save_data(data)
        return {"ok": ok}

    # ===================== معلومات قاعدة البيانات =====================
    def get_db_info(self):
        return db.get_db_info()

    def export_mdb_to_sqlite(self):
        return db.export_mdb_to_sqlite()

    def get_app_info(self):
        return {
            'name': 'نظام ميزان الشاحنات v52',
            'version': '52',
            'db_path': str(db.MDB_FILE),
            'app_dir': db.BASE
        }

    # ===================== تصدير =====================
    def handle_export(self, data):
        """تصدير PDF/Excel/Word"""
        try:
            import webview
            fmt = str(data.get("format", "pdf")).lower()
            kind = str(data.get("kind", "report"))
            title = str(data.get("title", "تقرير"))
            headers = data.get("headers") or []
            rows = data.get("rows") or []
            totals = data.get("totals") or []
            size = str(data.get("size", "A4"))
            header_info = data.get("header") or {}

            out_dir = os.path.join(db.BASE, "طباعة")
            os.makedirs(out_dir, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            ext = {"pdf": "pdf", "xlsx": "xlsx", "docx": "docx"}.get(fmt, "pdf")
            filename = f"{'تذكرة' if kind == 'ticket' else 'تقرير'}_{stamp}.{ext}"
            out_path = os.path.join(out_dir, filename)

            if fmt == "xlsx":
                ok, err = self._make_xlsx(title, headers, rows, totals, out_path)
            elif fmt == "docx":
                ok, err = self._make_docx(title, headers, rows, totals, out_path)
            else:
                ok, err = self._make_pdf(title, headers, rows, totals, size, header_info, out_path)

            if not ok:
                return {"ok": False, "error": err or "فشل إنشاء الملف"}

            # قراءة الملف وإرجاع base64
            with open(out_path, "rb") as f:
                file_bytes = f.read()
            b64 = base64.b64encode(file_bytes).decode("ascii")

            # فتح نافذة حفظ
            try:
                result = webview.windows[0].create_file_dialog(
                    webview.SAVE_DIALOG, save_filename=filename)
                if result:
                    with open(result, "wb") as f:
                        f.write(file_bytes)
                    return {"ok": True, "path": result}
            except:
                pass

            return {"ok": True, "path": out_path, "filename": filename, "data": b64}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def _make_pdf(self, title, headers, rows, totals, size, header_info, out_path):
        """إنشاء PDF عبر reportlab"""
        try:
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.ttfonts import TTFont
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer
            from reportlab.lib.styles import ParagraphStyle
            from reportlab.lib.enums import TA_RIGHT, TA_CENTER
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4, A5, landscape
        except ImportError:
            return False, "مكتبة reportlab غير مثبتة. شغل: pip install reportlab arabic-reshaper python-bidi"

        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
        except ImportError:
            return False, "مكتبة arabic-reshaper غير مثبتة"

        font_path = None
        for cand in [r"C:\Windows\Fonts\tahoma.ttf",
                     "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]:
            if os.path.exists(cand):
                font_path = cand
                break
        if not font_path:
            return False, "لا يوجد خط Tahoma"

        try:
            pdfmetrics.registerFont(TTFont('AR', font_path))
        except:
            pass

        def shape(text):
            try:
                return get_display(arabic_reshaper.reshape(str(text)))
            except:
                return str(text)

        st = ParagraphStyle('ar', fontName='AR', fontSize=8.5, alignment=TA_RIGHT, leading=12)
        sth = ParagraphStyle('arh', fontName='AR', fontSize=14, alignment=TA_CENTER, leading=18)
        sts = ParagraphStyle('ars', fontName='AR', fontSize=10, alignment=TA_CENTER, leading=14)

        ps = A4
        doc = SimpleDocTemplate(out_path, pagesize=ps, rightMargin=22, leftMargin=22,
                                topMargin=26, bottomMargin=26)

        story = []
        if header_info.get('showHeader'):
            if header_info.get('line1'):
                story.append(Paragraph(shape(header_info['line1']), sts))
            if header_info.get('line2'):
                story.append(Paragraph(shape(header_info['line2']), sts))
            if header_info.get('line3'):
                story.append(Paragraph(shape(header_info['line3']), sts))
            story.append(Spacer(1, 10))

        story.append(Paragraph(shape(title), sth))
        story.append(Spacer(1, 8))

        if totals:
            for t in totals:
                story.append(Paragraph(shape(t), sts))
            story.append(Spacer(1, 8))

        headers_rev = list(reversed(headers))
        data = [[Paragraph(shape(h), st) for h in headers_rev]]
        for row in rows:
            data.append([Paragraph(shape(str(v)), st) for v in reversed(list(row))])

        tbl = Table(data, repeatRows=1)
        tbl.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#0f766e")),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ('FONTSIZE', (0, 0), (-1, -1), 8),
        ]))
        story.append(tbl)

        story.append(Spacer(1, 14))
        story.append(Paragraph(shape(f"تاريخ الطباعة: {datetime.now().strftime('%Y-%m-%d %H:%M')}"), sts))

        doc.build(story)
        return os.path.exists(out_path) and os.path.getsize(out_path) > 1000, ""

    def _make_xlsx(self, title, headers, rows, totals, out_path):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
        except ImportError:
            return False, "openpyxl غير مثبتة"

        wb = Workbook()
        ws = wb.active
        ws.title = "تقرير"
        ws.sheet_view.rightToLeft = True

        ws['A1'] = title
        ws['A1'].font = Font(bold=True, size=14)
        if totals:
            ws['A2'] = " | ".join(str(t) for t in totals)

        header_row = 4
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=ci, value=h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0F766E")
            cell.alignment = Alignment(horizontal="center")

        for ri, row in enumerate(rows, start=header_row + 1):
            for ci, v in enumerate(row, start=1):
                cell = ws.cell(row=ri, column=ci, value=v)
                cell.alignment = Alignment(horizontal="center")

        wb.save(out_path)
        return True, ""

    def _make_docx(self, title, headers, rows, totals, out_path):
        try:
            from docx import Document
            from docx.shared import Pt
            from docx.enum.text import WD_ALIGN_PARAGRAPH
        except ImportError:
            return False, "python-docx غير مثبتة"

        doc = Document()
        h = doc.add_heading(title, level=1)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for t in (totals or []):
            p = doc.add_paragraph(str(t))
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'
        for i, hh in enumerate(headers):
            table.rows[0].cells[i].text = str(hh)
        for row in rows:
            cells = table.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = "" if v is None else str(v)
        doc.save(out_path)
        return True, ""

    # ===================== النسخ الاحتياطي =====================
    def backup(self):
        return do_backup()

    def list_backups(self):
        return list_backups()

    def restore_backup(self, name):
        return do_restore_zip(os.path.join(db.BASE, 'backups', name))

    def delete_backup(self, name):
        try:
            path = os.path.join(db.BASE, 'backups', name)
            if os.path.exists(path):
                os.remove(path)
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def open_backup_folder(self):
        try:
            import webview
            backup_dir = os.path.join(db.BASE, 'backups')
            os.makedirs(backup_dir, exist_ok=True)
            if os.name == 'nt':
                os.startfile(backup_dir)
            return {"ok": True, "folder": backup_dir}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    # ===================== الطباعة =====================
    def print_html(self, html_content):
        try:
            import webview
            webview.windows[0].evaluate_js(f"""
                var w = window.open('', '_blank', 'width=800,height=600');
                w.document.write({json.dumps(html_content)});
                w.document.close();
                w.focus();
                setTimeout(function() {{ w.print(); }}, 300);
            """)
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    # ===================== رفع قاعدة بيانات =====================
    def upload_db_file(self):
        """فتح نافذة اختيار ملف قاعدة بيانات"""
        try:
            import webview
            result = webview.windows[0].create_file_dialog(
                webview.OPEN_DIALOG,
                file_types=['Database Files (*.mdb;*.sqlite;*.json;*.zip)', 'All Files (*.*)']
            )
            if result:
                filepath = result if isinstance(result, str) else result[0]
                # نسخ احتياطي أولاً
                do_backup()
                # نسخ الملف
                import shutil
                if filepath.endswith('.mdb'):
                    shutil.copyfile(filepath, db.MDB_FILE)
                elif filepath.endswith('.sqlite'):
                    shutil.copyfile(filepath, db.SQLITE_FILE)
                elif filepath.endswith('.json'):
                    shutil.copyfile(filepath, db.JSON_FILE)
                elif filepath.endswith('.zip'):
                    do_restore_zip(filepath)
                return {"ok": True, "what": filepath}
            return {"ok": False, "error": "لم يتم اختيار ملف"}
        except Exception as e:
            return {"ok": False, "error": str(e)}
