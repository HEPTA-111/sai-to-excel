# sai-to-excel

A Python utility to convert `.sai` (Simply/Sage Accounting XML-like) files into clean and simple Excel workbooks.

## About The Project

This script provides a straightforward way to batch-convert proprietary `.sai` files into a more accessible `.xlsx` format. It is designed to be run from the command line and can process entire directory trees at once.

### Features

-   **Recursive Search:** Automatically finds all `.sai` files within a specified root directory and its subdirectories.
-   **XML Parsing:** Correctly interprets the `.sai` file structure as XML and flattens the nested tags into a tabular format.
-   **Clean Output:** Produces one `.xlsx` file for each `.sai` file found.
-   **Simple Data Sheet:** Each Excel workbook contains a single sheet named `data` with the raw tag names as headers and their corresponding values as data.

## Getting Started

Follow these steps to get a local copy up and running.

### Prerequisites

-   Python 3.8+
-   Git

### Installation & Setup

1.  **Clone the repository:**
    ```bash
    git clone [https://github.com/HEPTA-111/sai-to-excel.git](https://github.com/HEPTA-111/sai-to-excel.git)
    cd sai-to-excel
    ```

2.  **Create and activate a virtual environment:**
    It's recommended to use a virtual environment to manage dependencies.

    * Create the environment:
        ```bash
        python -m venv .venv
        ```

    * Activate the environment:
        * **Windows (PowerShell):**
            ```powershell
            .\.venv\Scripts\Activate.ps1
            ```
        * **macOS / Linux:**
            ```bash
            source .venv/bin/activate
            ```

3.  **Install dependencies:**
    ```bash
    pip install -r requirements.txt
    ```

## Usage

Run the script from the root directory of the project, pointing it to the folder you want to scan and specifying an output directory for the converted Excel files.

**Example:**
To scan the current folder (`.`) and save the `.xlsx` files into a new subfolder named `sai_parsed_xlsx`, run the following command:

```bash
python sai_to_excel_parse_only.py -r . -o ./sai_parsed_xlsx