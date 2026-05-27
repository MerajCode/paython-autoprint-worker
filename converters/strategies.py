import os
import textwrap
from abc import ABC, abstractmethod
from PIL import Image
import fitz  # PyMuPDF

# Conditionally import win32com to avoid crashing on non-Windows platforms (though we are running on Windows)
try:
    import win32com.client
    import pythoncom
    HAS_PYWIN32 = True
except ImportError:
    HAS_PYWIN32 = False


class ConverterStrategy(ABC):
    """
    Abstract Base Class for file conversion strategies (Strategy Pattern).
    """
    @abstractmethod
    def can_handle(self, extension: str) -> bool:
        """
        Returns True if this strategy can handle the given file extension (e.g. '.docx').
        """
        pass

    @abstractmethod
    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        """
        Performs the file conversion to PDF.
        """
        pass


class ImageConverterStrategy(ConverterStrategy):
    """
    Strategy to convert images (PNG, JPEG, JPG) to PDF using Pillow.
    """
    def can_handle(self, extension: str) -> bool:
        return extension in (".png", ".jpg", ".jpeg", ".bmp", ".gif")

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        if progress_callback:
            progress_callback(40, "Opening and preparing image file")
        with Image.open(input_path) as img:
            # Convert to RGB mode (discards alpha channel or transparent background properly)
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                if img.mode == "RGBA":
                    bg.paste(img, mask=img.split()[3])
                elif img.mode == "LA":
                    bg.paste(img, mask=img.split()[1])
                else:
                    bg.paste(img.convert("RGBA"), mask=img.convert("RGBA").split()[3])
                rgb_img = bg
            elif img.mode != "RGB":
                rgb_img = img.convert("RGB")
            else:
                rgb_img = img.copy()

            rgb_img.save(output_path, "PDF", resolution=100.0)


class WordConverterStrategy(ConverterStrategy):
    """
    Strategy to convert Word documents (.doc, .docx) to PDF using MS Word COM automation.
    """
    def can_handle(self, extension: str) -> bool:
        return extension in (".doc", ".docx")

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        if not HAS_PYWIN32:
            raise RuntimeError("pywin32 library is not installed. Word conversion is unavailable.")

        # Initialize COM libraries for this thread
        pythoncom.CoInitialize()
        word_app = None
        doc = None
        try:
            if progress_callback:
                progress_callback(40, "Initializing Microsoft Word Application")
            # Start Word in a clean independent process
            word_app = win32com.client.DispatchEx('Word.Application')
            word_app.Visible = False
            word_app.DisplayAlerts = False

            abs_input = os.path.abspath(input_path).replace('/', '\\')
            abs_output = os.path.abspath(output_path).replace('/', '\\')

            if progress_callback:
                progress_callback(60, f"Opening Word document: {os.path.basename(input_path)}")
            doc = word_app.Documents.Open(abs_input, ReadOnly=True)
            
            if progress_callback:
                progress_callback(80, "Exporting Word document to PDF")
            # FileFormat=17 is wdFormatPDF
            doc.SaveAs(abs_output, FileFormat=17)
        except Exception as e:
            raise RuntimeError(f"Word to PDF conversion failed: {str(e)}") from e
        finally:
            try:
                if doc:
                    doc.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if word_app:
                    word_app.Quit()
            except Exception:
                pass
            # Uninitialize COM libraries
            pythoncom.CoUninitialize()


class ExcelConverterStrategy(ConverterStrategy):
    """
    Strategy to convert Excel spreadsheets (.xls, .xlsx) to PDF using MS Excel COM automation.
    """
    def can_handle(self, extension: str) -> bool:
        return extension in (".xls", ".xlsx")

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        if not HAS_PYWIN32:
            raise RuntimeError("pywin32 library is not installed. Excel conversion is unavailable.")

        pythoncom.CoInitialize()
        excel_app = None
        wb = None
        try:
            if progress_callback:
                progress_callback(40, "Initializing Microsoft Excel Application")
            excel_app = win32com.client.DispatchEx('Excel.Application')
            excel_app.Visible = False
            excel_app.DisplayAlerts = False

            abs_input = os.path.abspath(input_path).replace('/', '\\')
            abs_output = os.path.abspath(output_path).replace('/', '\\')

            if progress_callback:
                progress_callback(60, f"Opening Excel workbook: {os.path.basename(input_path)}")
            wb = excel_app.Workbooks.Open(abs_input, ReadOnly=True)
            
            if progress_callback:
                progress_callback(80, "Exporting Excel workbook to PDF")
            # xlTypePDF is 0
            wb.ExportAsFixedFormat(0, abs_output)
        except Exception as e:
            raise RuntimeError(f"Excel to PDF conversion failed: {str(e)}") from e
        finally:
            try:
                if wb:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel_app:
                    excel_app.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


class PowerPointConverterStrategy(ConverterStrategy):
    """
    Strategy to convert PowerPoint presentations (.ppt, .pptx) to PDF using MS PowerPoint COM automation.
    """
    def can_handle(self, extension: str) -> bool:
        return extension in (".ppt", ".pptx")

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        if not HAS_PYWIN32:
            raise RuntimeError("pywin32 library is not installed. PowerPoint conversion is unavailable.")

        pythoncom.CoInitialize()
        ppt_app = None
        pres = None
        try:
            if progress_callback:
                progress_callback(40, "Initializing Microsoft PowerPoint Application")
            ppt_app = win32com.client.DispatchEx('PowerPoint.Application')

            abs_input = os.path.abspath(input_path).replace('/', '\\')
            abs_output = os.path.abspath(output_path).replace('/', '\\')

            if progress_callback:
                progress_callback(60, f"Opening PowerPoint presentation: {os.path.basename(input_path)}")
            # Open presentation without opening a GUI window
            # 1 = ReadOnly, 0 = Untitled (False), 0 = WithWindow (False)
            pres = ppt_app.Presentations.Open(abs_input, ReadOnly=True, WithWindow=False)
            
            if progress_callback:
                progress_callback(80, "Exporting PowerPoint presentation to PDF")
            # ppSaveAsPDF is 32
            pres.SaveAs(abs_output, 32)
        except Exception as e:
            raise RuntimeError(f"PowerPoint to PDF conversion failed: {str(e)}") from e
        finally:
            try:
                if pres:
                    pres.Close()
            except Exception:
                pass
            try:
                if ppt_app:
                    ppt_app.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


class TextConverterStrategy(ConverterStrategy):
    """
    Strategy to convert Text documents (.txt) to PDF using PyMuPDF (fitz) text layout.
    """
    def can_handle(self, extension: str) -> bool:
        return extension in (".txt",)

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        try:
            if progress_callback:
                progress_callback(40, "Reading raw text file")
            # Read text with fallback encoding handling
            with open(input_path, 'r', encoding='utf-8', errors='ignore') as f:
                text = f.read()

            doc = fitz.open()
            
            # PDF Page settings (A4 Size: 595 x 842 points)
            page_width, page_height = 595, 842
            margin = 50
            font_size = 10
            line_height = 13
            max_chars_line = 85
            max_lines_page = 54  # (842 - 100) / 13
            
            # Word wrapping
            lines = []
            for paragraph in text.splitlines():
                if not paragraph.strip():
                    lines.append("")
                else:
                    lines.extend(textwrap.wrap(paragraph, width=max_chars_line))
            
            # Group lines into pages
            pages_data = [lines[i:i + max_lines_page] for i in range(0, len(lines), max_lines_page)]
            
            if not pages_data:
                # Empty file produces 1 empty page
                doc.new_page(width=page_width, height=page_height)
            else:
                for page_lines in pages_data:
                    page = doc.new_page(width=page_width, height=page_height)
                    for idx, line in enumerate(page_lines):
                        y_pos = margin + idx * line_height
                        # Courier font is standard and monospaced, perfect for text formatting
                        page.insert_text((margin, y_pos), line, fontsize=font_size, fontname="courier")
            
            doc.save(output_path)
            doc.close()
        except Exception as e:
            raise RuntimeError(f"Text to PDF conversion failed: {str(e)}") from e


class PdfConverterStrategy(ConverterStrategy):
    """
    Strategy for files that are already PDF. Just copies the file to the output path.
    """
    def can_handle(self, extension: str) -> bool:
        return extension == ".pdf"

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> None:
        if progress_callback:
            progress_callback(50, "Preparing PDF file")
        if os.path.abspath(input_path) != os.path.abspath(output_path):
            import shutil
            shutil.copyfile(input_path, output_path)
