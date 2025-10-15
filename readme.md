# Data Pull Script

## Overview

This project automates the extraction of structured data from multiple Excel files and compiles it into a consolidated report.
It uses **multithreading** for concurrent file processing and outputs a formatted Excel report.

---

## Components

### 1. `script.py`

Handles file reading, data extraction, and report generation.

#### **Main Features**

* Reads multiple Excel files and extracts data from specific sheets and cells.
* Processes files concurrently using multithreading.
* Generates a formatted report with headers, cell formatting, and column width adjustments.

#### **Dependencies**

* `pandas` — Excel reading and manipulation
* `os` — Directory and file management
* `xlsxwriter` — Excel report creation
* `settings` — Custom configuration module
* `extra_class` — Custom threading utility

---

## Functions

### **`read_file(file_names: list[str]) -> dict`**

Reads Excel files and extracts key data points from each sheet.

**Parameters**

* `file_names`: List of Excel file names to process

**Returns**

* Dictionary containing extracted data from each file and sheet

**Process**

1. Iterates through the provided Excel files.
2. Extracts predefined cell values and row/column data.
3. Handles missing data gracefully.
4. Compiles results into a structured dictionary.

---

### **`thread()`**

Runs the `read_file` function across multiple directories concurrently.

**Process**

1. Lists files from predefined directories.
2. Creates and starts multiple threads for each directory.
3. Waits for all threads to finish.
4. Merges results from all threads into a single dictionary.

**Returns**

* Dictionary of combined data from all directories

---

### **`build_ds_report(ds_results: dict, workbook: xlsxwriter.Workbook)`**

Generates the Excel report from the extracted dataset.

**Parameters**

* `ds_results`: Data dictionary from `read_file`/`thread`
* `workbook`: Target `xlsxwriter.Workbook` object

**Process**

1. Adds and formats a new worksheet.
2. Writes headers, formats data rows, and adjusts column widths.
3. Saves the report to the output directory.

---

### **`main()`**

Orchestrates the workflow of reading files, processing data, and generating reports.

**Process**

1. Initializes settings.
2. Prompts the user for input type (file or folder).
3. Reads input accordingly.
4. Builds and saves the report.

**Execution**
The function runs automatically when executing the script directly:

```bash
python script.py
```

---

## `extra_class.py`

Custom thread class to capture return values from threads.

### **Class: `ReturnValueThread`**

Extends Python’s built-in `threading.Thread` to retrieve return values from target functions.

**Attributes**

* `result`: Stores the return value of the target function

**Methods**

* `__init__(self, *args, **kwargs)` — Initializes the thread
* `run(self)` — Executes the target function and captures its result
* `join(self, *args, **kwargs)` — Waits for thread completion and returns the result

---

### **Usage Example**

```python
from extra_class import ReturnValueThread

def sample_function(x, y):
    return x + y

# Create and start the thread
thread = ReturnValueThread(target=sample_function, args=(10, 20))
thread.start()

# Wait for completion and get the result
result = thread.join()
print(f"Result: {result}")  # Output: Result: 30
```

---

## How to Use

1. Install dependencies:

   ```bash
   pip install pandas xlsxwriter
   ```
2. Place input Excel files into the appropriate input directories.
3. Run the script:

   ```bash
   python script.py
   ```
4. Follow the prompt to specify whether you’re reading from a file or folder.
5. The processed report will be generated in the `./output` directory.

---

## Directory Structure

```
project_root/
│
├── script.py
├── extra_class.py
├── settings.py
├── input/
│   ├── file1.xlsx
│   └── file2.xlsx
├── output/
│   └── ds_report.xlsx
└── README.md
```

---

## Summary

This project demonstrates:

* Concurrent data processing using threads
* Automated Excel data extraction and formatting
* Scalable and modular code structure for data workflows

---

**Author:** Vinh Quang Dang
**Language:** Python 3.x
