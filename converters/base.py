import os
from abc import ABC, abstractmethod
from .strategies import (
    ConverterStrategy,
    ImageConverterStrategy,
    WordConverterStrategy,
    ExcelConverterStrategy,
    PowerPointConverterStrategy,
    TextConverterStrategy,
    PdfConverterStrategy
)

class DocumentConverter(ABC):
    """
    Abstract Base Component in the Decorator Pattern.
    Defines the interface for all document converters and decorators.
    """
    @abstractmethod
    def convert(self, input_path: str, output_path: str, progress_callback = None) -> str:
        """
        Converts the input file and returns the path to the generated PDF.
        
        Args:
            input_path (str): Path to the source document.
            output_path (str): Target path for the output PDF.
            progress_callback (callable, optional): Callback with signature (percent: int, step: str)
            
        Returns:
            str: Path to the generated PDF.
        """
        pass


class BaseDocumentConverter(DocumentConverter):
    """
    Concrete Component in the Decorator Pattern.
    Delegates the actual conversion to a matching ConverterStrategy (Strategy Pattern).
    """
    def __init__(self):
        # Register available strategies (Strategy Pattern)
        self._strategies = [
            ImageConverterStrategy(),
            WordConverterStrategy(),
            ExcelConverterStrategy(),
            PowerPointConverterStrategy(),
            TextConverterStrategy(),
            PdfConverterStrategy()
        ]

    def _get_strategy(self, input_path: str) -> ConverterStrategy:
        """
        Selects the appropriate strategy based on the file extension.
        """
        ext = os.path.splitext(input_path)[1].lower()
        for strategy in self._strategies:
            if strategy.can_handle(ext):
                return strategy
        raise ValueError(f"Unsupported file format: {ext}")

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> str:
        """
        Runs the strategy matching the input file's extension.
        """
        if not os.path.isfile(input_path):
            raise FileNotFoundError(f"Input file not found: {input_path}")
            
        # Ensure output directory exists
        out_dir = os.path.dirname(os.path.abspath(output_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
            
        if progress_callback:
            progress_callback(10, "Determining converter strategy")
            
        strategy = self._get_strategy(input_path)
        
        if progress_callback:
            progress_callback(30, f"Executing conversion strategy ({strategy.__class__.__name__})")
            
        strategy.convert(input_path, output_path, progress_callback)
        
        if progress_callback:
            progress_callback(100, "Core document conversion completed")
            
        return os.path.abspath(output_path)


class ConverterDecorator(DocumentConverter):
    """
    Abstract Decorator in the Decorator Pattern.
    Maintains a reference to a DocumentConverter component and delegates to it.
    """
    def __init__(self, wrapped: DocumentConverter):
        self.wrapped = wrapped

    def convert(self, input_path: str, output_path: str, progress_callback = None) -> str:
        return self.wrapped.convert(input_path, output_path, progress_callback)
