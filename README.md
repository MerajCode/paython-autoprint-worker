# Modular Print & Conversion Python Worker

This is a production-grade, modular Python worker designed for silent printing, document conversion, and grayscale processing on Windows. It is structured using **Strategy** and **Decorator** design patterns, making it highly modular and easily extendable.

The worker supports dual-execution modes:
1. **Direct CLI Mode**: Execute a single print/conversion job directly from the command line.
2. **JSON IPC Mode**: Run as a persistent background process that communicates with a host application (like Electron) via standard input/output (`stdin`/`stdout`) using sequential JSON lines.

---

## Folder Structure

```text
paython-autoprint-worker/
 ├── worker.py              # CLI & JSON IPC entry point
 ├── requirements.txt       # Dependencies list
 ├── converters/            # Design patterns core package
 │    ├── __init__.py
 │    ├── base.py           # Decorator component interfaces
 │    ├── strategies.py     # Concrete conversion strategies (Image, Word, Excel, Text...)
 │    └── decorators.py     # Concrete decorators (Grayscale, SumatraPDF Print)
 │
 ├── utils/                 # Utilities package
 │    ├── __init__.py
 │    ├── logger.py         # Dual Console/JSON structured logger
 │    └── paths.py          # Relative path and validation helpers
 │
 └── resources/             # Binary Assets
      └── SumatraPDF.exe    # Silent PDF printing engine
```

---

## Direct CLI Mode Arguments

You can run `worker.py` directly from your terminal or command prompt with the following arguments:

| Argument | Shorthand | Type | Default | Description |
|---|---|---|---|---|
| `--input` | `-i` | `str` | *Required* | Path to the source document (e.g. `.png`, `.jpg`, `.txt`, `.docx`, `.xlsx`, `.pptx`). |
| `--output` | `-o` | `str` | Same dir | Target output path for the generated PDF. Defaults to input directory. |
| `--grayscale` | `-g` | Flag | `False` | Rasterizes and converts the generated PDF to high-quality grayscale (B&W). |
| `--print` | `-p` | Flag | `False` | Prints the document silently after conversion. |
| `--printer` | *None* | `str` | Default | Target printer name. Specifying this automatically implies `--print`. |
| `--copies` | `-c` | `int` | `1` | Number of copies to print. |
| `--sumatra-path`| *None* | `str` | Auto | Custom absolute path to `SumatraPDF.exe`. |
| `--no-silent` | *None* | Flag | `False` | Disables silent printing (shows the standard Windows print dialog). |
| `--zoom` | `-z` | `float`| `2.0` | Grayscale rasterization DPI scale zoom factor (higher = crisper, larger file). |
| `--json` | *None* | Flag | `False` | Forces the worker into persistent JSON IPC stdin/stdout loop. |

### CLI Examples:

* **Convert Excel to PDF**:
  ```powershell
  python worker.py --input "C:\docs\sheet.xlsx" --output "C:\out\sheet.pdf"
  ```
* **Convert Image to Grayscale PDF**:
  ```powershell
  python worker.py --input "photo.png" --grayscale
  ```
* **Silent Print Word Document to a specific printer**:
  ```powershell
  python worker.py --input "contract.docx" --printer "HP LaserJet Pro" --copies 2
  ```

---

## JSON IPC Mode Protocol

If executed with `--json` or with stdin piped (non-interactive console), the worker runs a persistent event loop reading commands from `stdin` and returning results/progress logs on `stdout`.

### 1. Job Requests (`stdin`)
To run a print/convert job, write a single-line JSON string followed by a newline `\n`:
```json
{"action": "convert_print", "input": "C:\\docs\\doc.docx", "output": "C:\\out\\doc.pdf", "grayscale": true, "printer": "Canon G3000", "copies": 2, "queue_id": "job_1001"}
```

### 2. Job Success Response (`stdout`)
Once a job completes, the worker outputs a single-line JSON result:
```json
{"success": true, "pdf_path": "C:\\out\\doc.pdf", "queue_id": "job_1001"}
```

### 3. Job Error Response (`stdout`)
If a job fails, a structured error is output:
```json
{"success": false, "error": "Microsoft Excel could not open the file.", "traceback": "...stacktrace...", "queue_id": "job_1001"}
```

### 4. Progress Reporting (`stdout`)
During processing, the worker outputs progress status lines in real-time, allowing host applications to update progress bars:
```json
{"type": "progress", "percent": 40, "step": "Initializing Microsoft Word Application", "queue_id": "job_1001"}
{"type": "progress", "percent": 75, "step": "Grayscaling page 1/2", "queue_id": "job_1001"}
```

### 5. Health Ping (`stdin` / `stdout`)
You can send a ping request to check if the worker process is alive:
* **Request (`stdin`)**: `{"action": "ping", "queue_id": "ping_1"}`
* **Response (`stdout`)**: `{"success": true, "status": "pong", "queue_id": "ping_1"}`

---

## Electron (Node.js) Integration Example

```javascript
const { spawn } = require('child_process');
const path = require('path');

// Spawn the worker process
const worker = spawn('python', [path.join(__dirname, 'worker.py'), '--json']);

// 1. Send print/conversion job request
const job = {
    action: 'convert_print',
    input: 'C:\\Users\\Meraj\\Documents\\invoice.docx',
    output: 'C:\\Users\\Meraj\\Documents\\invoice.pdf',
    grayscale: true,
    printer: 'Microsoft Print to PDF',
    queue_id: 'invoice_print_job_1'
};
worker.stdin.write(JSON.stringify(job) + '\n');

// 2. Parse progress and completion events
worker.stdout.on('data', (data) => {
    const lines = data.toString().split('\n');
    for (const line of lines) {
        if (!line.trim()) continue;
        try {
            const message = JSON.parse(line);
            
            if (message.type === 'progress') {
                console.log(`[Progress] Job ${message.queue_id}: ${message.percent}% - ${message.step}`);
                // Update your Electron progress bar UI here
            } else if (message.success) {
                console.log(`[Success] PDF generated at: ${message.pdf_path}`);
            } else {
                console.error(`[Error] Job failed: ${message.error}`);
            }
        } catch (err) {
            // Non-JSON standard console logs
        }
    }
});
```

---

## Design Patterns Under the Hood

### **Strategy Pattern** (File Conversions)
- **Interface**: `ConverterStrategy`
- **Context**: `BaseDocumentConverter` (resolves strategies using file extensions).
- **Strategies**:
  - `ImageConverterStrategy` (uses `Pillow`)
  - `WordConverterStrategy`, `ExcelConverterStrategy`, `PowerPointConverterStrategy` (uses `pywin32` COM interfaces)
  - `TextConverterStrategy` (uses `PyMuPDF`)

### **Decorator Pattern** (Pre/Post Processing)
- **Interface**: `DocumentConverter`
- **Concrete Component**: `BaseDocumentConverter`
- **Decorators**:
  - `GrayscaleDecorator` (rasterizes PDF pages to 8-bit gray images)
  - `PrintDecorator` (silent prints PDF pages using SumatraPDF)
- Allows building custom pipelines on the fly:
  `PrintDecorator(GrayscaleDecorator(BaseDocumentConverter()))`
