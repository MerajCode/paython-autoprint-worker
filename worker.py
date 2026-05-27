import sys
import os
import json
import argparse
import traceback
from converters.base import BaseDocumentConverter
from converters.decorators import GrayscaleDecorator, PrintDecorator
from utils.logger import setup_logger
from utils.paths import resolve_path, validate_file_access

def get_default_output_path(input_path: str) -> str:
    """
    Generates a default output PDF path in the same directory as the input file.
    """
    base, _ = os.path.splitext(input_path)
    return base + ".pdf"


def run_job(params: dict, logger, json_mode: bool = False) -> dict:
    """
    Constructs the converter decorator pipeline and runs the job.
    
    Args:
        params (dict): Job parameters.
        logger: Logger instance.
        json_mode (bool): Whether logging is in JSON/IPC format.
        
    Returns:
        dict: Result dictionary containing success status and paths/errors.
    """
    action = params.get("action", "convert")
    input_path = params.get("input")
    output_path = params.get("output")
    grayscale = params.get("grayscale", False)
    should_print = params.get("print", False) or bool(params.get("printer"))
    printer = params.get("printer")
    copies = int(params.get("copies", 1))
    sumatra_path = params.get("sumatra_path")
    silent = params.get("silent", True)
    zoom = float(params.get("zoom", 2.0))
    queue_id = params.get("queue_id")
    
    # Advanced print parameters
    paper = params.get("paper")
    orientation = params.get("orientation")
    duplex = params.get("duplex")
    scaling = params.get("scaling")

    # Validation
    if not input_path:
        raise ValueError("Input file path is required.")

    resolved_input = resolve_path(input_path)
    if not validate_file_access(resolved_input, must_exist=True):
        raise FileNotFoundError(f"Input file does not exist or is an invalid/unsafe format: {input_path}")

    if not output_path:
        resolved_output = get_default_output_path(resolved_input)
    else:
        resolved_output = resolve_path(output_path)

    # Progress bar reporter callback
    def progress_callback(percent: int, step: str):
        msg = {
            "type": "progress",
            "percent": percent,
            "step": step,
            "queue_id": queue_id
        }
        if json_mode:
            print(json.dumps(msg))
            sys.stdout.flush()
        else:
            # Inline terminal overwrite progress report
            sys.stdout.write(f"\r[Progress {percent}%] {step}...")
            sys.stdout.flush()
            if percent == 100:
                sys.stdout.write("\n")

    # Core log trace
    logger.info(
        f"Processing job: input={resolved_input}, output={resolved_output}, grayscale={grayscale}, print={should_print}",
        extra={"queue_id": queue_id, "action": action}
    )

    # 1. Instantiate the core converter (Strategy context)
    converter = BaseDocumentConverter()

    # 2. Apply Grayscale Decorator if requested
    if grayscale:
        logger.info("Applying GrayscaleDecorator", extra={"queue_id": queue_id, "action": action})
        converter = GrayscaleDecorator(converter, zoom=zoom)

    # 3. Apply Print Decorator if printing is requested
    if should_print:
        logger.info(
            f"Applying PrintDecorator (printer={printer or 'Default'}, copies={copies}, silent={silent})",
            extra={"queue_id": queue_id, "action": action}
        )
        converter = PrintDecorator(
            converter,
            printer_name=printer,
            sumatra_path=sumatra_path,
            silent=silent,
            copies=copies,
            paper=paper,
            orientation=orientation,
            duplex=duplex,
            scaling=scaling
        )

    # 4. Run the pipeline with progress tracking
    final_pdf_path = converter.convert(resolved_input, resolved_output, progress_callback=progress_callback)
    
    logger.info("Job completed successfully.", extra={"queue_id": queue_id, "action": action})
    
    return {
        "success": True,
        "pdf_path": final_pdf_path,
        "queue_id": queue_id
    }


def main():
    parser = argparse.ArgumentParser(
        description="Modular Python Print & Conversion Worker (Strategy + Decorator Patterns)"
    )
    
    # CLI mode arguments
    parser.add_argument("--input", "-i", type=str, help="Path to input document (image, docx, xlsx, pptx, txt)")
    parser.add_argument("--output", "-o", type=str, help="Path for output PDF. Defaults to input directory.")
    parser.add_argument("--grayscale", "-g", action="store_true", help="Convert output PDF to grayscale")
    parser.add_argument("--print", "-p", action="store_true", help="Print the document silently after conversion")
    parser.add_argument("--printer", type=str, help="Target printer name (implies --print)")
    parser.add_argument("--copies", "-c", type=int, default=1, help="Number of print copies (default: 1)")
    parser.add_argument("--sumatra-path", type=str, help="Path to SumatraPDF.exe binary")
    parser.add_argument("--paper", type=str, help="SumatraPDF print setting: paper size (e.g. A4, Letter)")
    parser.add_argument("--orientation", type=str, help="SumatraPDF print setting: page orientation (e.g. portrait, landscape)")
    parser.add_argument("--duplex", type=str, help="SumatraPDF print setting: duplex mode (e.g. simplex, duplexlong, duplexshort)")
    parser.add_argument("--scaling", type=str, help="SumatraPDF print setting: scaling mode (e.g. fit, shrink, noscale)")
    parser.add_argument("--no-silent", action="store_true", help="Disable silent printing mode (shows print dialog)")
    parser.add_argument("--zoom", "-z", type=float, default=2.0, help="Grayscale rasterization scale/DPI zoom factor (default: 2.0)")
    
    # IPC mode argument
    parser.add_argument("--json", action="store_true", help="Run in JSON IPC mode reading jobs sequentially from stdin")
    
    args = parser.parse_args()

    # Determine logger mode
    json_mode = args.json or not sys.stdout.isatty()
    logger = setup_logger("worker", json_mode=json_mode)

    # 1. JSON IPC Mode
    if args.json or (not args.input and not sys.stdin.isatty()):
        logger.info("Worker started in JSON IPC mode. Waiting for stdin inputs...")
        
        for line in sys.stdin:
            line = line.strip()
            if not line:
                continue
                
            try:
                job_data = json.loads(line)
                queue_id = job_data.get("queue_id")
                
                # Check for ping health check
                if job_data.get("action") == "ping":
                    print(json.dumps({"success": True, "status": "pong", "queue_id": queue_id}))
                    sys.stdout.flush()
                    continue
                
                result = run_job(job_data, logger, json_mode=True)
                print(json.dumps(result))
            except Exception as e:
                logger.error(f"Error processing job: {str(e)}")
                print(json.dumps({
                    "success": False,
                    "error": str(e),
                    "traceback": traceback.format_exc(),
                    "queue_id": job_data.get("queue_id") if 'job_data' in locals() else None
                }))
            sys.stdout.flush()
            
    # 2. Direct CLI Mode
    else:
        if not args.input:
            parser.print_help()
            sys.exit(1)
            
        params = {
            "input": args.input,
            "output": args.output,
            "grayscale": args.grayscale,
            "print": args.print or bool(args.printer),
            "printer": args.printer,
            "copies": args.copies,
            "sumatra_path": args.sumatra_path,
            "silent": not args.no_silent,
            "zoom": args.zoom,
            "queue_id": "direct_cli",
            "paper": args.paper,
            "orientation": args.orientation,
            "duplex": args.duplex,
            "scaling": args.scaling
        }
        
        try:
            result = run_job(params, logger, json_mode=json_mode)
            print(f"\n[Success] Output PDF: {result['pdf_path']}")
        except Exception as e:
            logger.error(f"Execution failed: {str(e)}")
            traceback.print_exc()
            sys.exit(1)


if __name__ == "__main__":
    main()
