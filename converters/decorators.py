import os
import subprocess
import shutil
import fitz  # PyMuPDF
from PIL import Image
from .base import ConverterDecorator, DocumentConverter

class GrayscaleDecorator(ConverterDecorator):
    """
    Concrete Decorator that converts the output PDF to Grayscale.
    It renders each page to a crisp image, grayscales it, and compiles
    them back into a single PDF.
    """
    def __init__(self, wrapped: DocumentConverter, zoom: float = 2.0):
        super().__init__(wrapped)
        self.zoom = zoom

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> str:
        # Scale progress for the wrapped converter from 0% to 50%
        def wrapped_callback(percent, step):
            if progress_callback:
                scaled = int((percent / 100.0) * 50)
                progress_callback(scaled, f"{step} (conversion)")

        # 1. Run the base/wrapped converter first to get the color PDF
        pdf_path = self.wrapped.convert(input_path, output_path, progress_callback=wrapped_callback)
        
        # 2. Perform the grayscale conversion on that PDF
        self._convert_to_grayscale(pdf_path, progress_callback)
        
        if progress_callback:
            progress_callback(100, "Grayscale conversion completed")
        return pdf_path

    def _convert_to_grayscale(self, pdf_path: str, progress_callback = None) -> None:
        doc = fitz.open(pdf_path)
        if len(doc) == 0:
            doc.close()
            return

        grayscale_images = []
        mat = fitz.Matrix(self.zoom, self.zoom)
        total_pages = len(doc)
        
        try:
            for page_num in range(total_pages):
                if progress_callback:
                    # Scale from 50% to 90%
                    percent = int(50 + (page_num / total_pages) * 40)
                    progress_callback(percent, f"Grayscaling page {page_num+1}/{total_pages}")
                page = doc[page_num]
                # Render page to high-quality image pixmap
                pix = page.get_pixmap(matrix=mat)
                
                # Convert fitz pixmap to Pillow Image
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                # Convert Pillow image to Grayscale (L = 8-bit pixels, black and white)
                gray_img = img.convert("L")
                grayscale_images.append(gray_img)
        finally:
            doc.close()

        if progress_callback:
            progress_callback(92, "Saving grayscaled PDF back to disk")
            
        # Save all grayscale images back to the PDF file path
        if grayscale_images:
            grayscale_images[0].save(
                pdf_path,
                format="PDF",
                save_all=True,
                append_images=grayscale_images[1:]
            )


class PrintDecorator(ConverterDecorator):
    """
    Concrete Decorator that prints the final generated PDF using SumatraPDF.
    """
    def __init__(
        self,
        wrapped: DocumentConverter,
        printer_name: str = None,
        sumatra_path: str = None,
        silent: bool = True,
        copies: int = 1,
        paper: str = None,
        orientation: str = None,
        duplex: str = None,
        scaling: str = None
    ):
        super().__init__(wrapped)
        self.printer_name = printer_name
        self.sumatra_path = sumatra_path
        self.silent = silent
        self.copies = copies
        self.paper = paper
        self.orientation = orientation
        self.duplex = duplex
        self.scaling = scaling

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> str:
        # Scale progress from 0% to 80%
        def wrapped_callback(percent, step):
            if progress_callback:
                scaled = int((percent / 100.0) * 80)
                progress_callback(scaled, step)

        # 1. Run the wrapped converter pipeline (which might include grayscaling)
        pdf_path = self.wrapped.convert(input_path, output_path, progress_callback=wrapped_callback)
        
        # 2. Print the final generated PDF
        if progress_callback:
            progress_callback(85, f"Locating print engine (SumatraPDF)")
            
        sumatra_exe = self._find_sumatra()
        
        if progress_callback:
            progress_callback(90, f"Sending print command to printer: {self.printer_name or 'Default'}")
            
        self._print_pdf(pdf_path, sumatra_exe)
        
        if progress_callback:
            progress_callback(100, "Print job sent successfully")
        return pdf_path

    def _find_sumatra(self) -> str:
        """
        Locates the SumatraPDF executable.
        """
        if self.sumatra_path and os.path.isfile(self.sumatra_path):
            return os.path.abspath(self.sumatra_path)
            
        # List of paths to search for SumatraPDF
        search_paths = [
            # Check resources folder relative to this file
            os.path.join(os.path.dirname(__file__), "..", "resources", "SumatraPDF.exe"),
            # Check resources folder in current working directory
            os.path.join(os.getcwd(), "resources", "SumatraPDF.exe"),
            # Check current working directory
            "SumatraPDF.exe",
            # Standard Program Files locations
            os.path.expandvars(r"%PROGRAMFILES%\SumatraPDF\SumatraPDF.exe"),
            os.path.expandvars(r"%PROGRAMFILES(X86)%\SumatraPDF\SumatraPDF.exe")
        ]
        
        for path in search_paths:
            if os.path.isfile(path):
                return os.path.abspath(path)
                
        # Check system PATH
        path_in_env = shutil.which("SumatraPDF.exe") or shutil.which("SumatraPDF")
        if path_in_env:
            return path_in_env
            
        raise FileNotFoundError(
            "SumatraPDF.exe not found. Please place SumatraPDF.exe in the 'resources/' folder, "
            "add it to your Windows System PATH, or pass its path via arguments."
        )

    def _print_pdf(self, pdf_path: str, sumatra_exe: str) -> None:
        cmd = [sumatra_exe]
        if self.silent:
            cmd.append("-silent")
            
        if self.printer_name:
            cmd.extend(["-print-to", self.printer_name])
        else:
            cmd.append("-print-to-default")
            
        # Compile print settings
        settings = []
        if self.copies > 1:
            settings.append(f"{self.copies}x")
            
        if self.paper and self.paper.lower() != "auto":
            settings.append(f"paper={self.paper}")
            
        if self.orientation and self.orientation.lower() != "autorotation":
            settings.append(self.orientation)
            
        if self.duplex:
            settings.append(self.duplex)
            
        if self.scaling and self.scaling.lower() != "none":
            settings.append(self.scaling)
            
        if settings:
            cmd.extend(["-print-settings", ",".join(settings)])
            
        cmd.append(os.path.abspath(pdf_path))
        
        # Execute printing
        try:
            result = subprocess.run(cmd, capture_output=True, text=True, check=True)
        except subprocess.CalledProcessError as e:
            error_msg = f"SumatraPDF execution failed: {e.stderr or e.stdout}"
            raise RuntimeError(error_msg) from e
