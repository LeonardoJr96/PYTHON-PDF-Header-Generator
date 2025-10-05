📄 PDF Header Generator
This is a Python automation tool designed to process PDF documents and inject crucial information—such as Machine data, Item, Weight, Mold Quantity, and Material—into the header of each page, leveraging data from an Excel database (.xlsx).

✨ Features
Smart Extraction: Analyzes the text of each PDF page to extract the Item Number, Machine, and Mold Quantity based on configurable delimiters.

Database Lookup: Uses an Excel spreadsheet (.xlsx) as a database to search for additional information such as the item's Weight and Material.

Automatic Calculation: Performs the final calculation of the required mold quantity based on the quantity extracted from the PDF and the "Figuras" (Figures) data from the Excel base.

Dynamic Watermark/Header: Generates a watermark PDF for each page with the processed data and merges it back into the original PDF, respecting the rotation (landscape/portrait) of each page.

Graphical Interface (GUI): Features a friendly interface built with Tkinter for file selection and starting the processing.

⚙️ Requirements
To run this application, you need to have Python installed (version 3.x recommended) and the following libraries with their minimum required versions:

PyPDF2 (>= 3.0.0)

pdfplumber (>= 0.7.6)

pandas (>= 1.5.0)

reportlab (>= 3.6.0)

openpyxl (Required for pandas to read/write .xlsx files)

tkinter (Usually included in the standard Python installation)

Installation
You can install all dependencies using the requirements.txt file:

pip install -r requirements.txt

🛠️ Initial Configuration (Code Adjustments)
Before running, you must configure the global variables inside the Python script (<your_script_file_name>.py) for the PDF data extraction to work correctly:

Variable

Description

Example (requires changing)

primeira_parte_item

Text that precedes the item number (the starting key).

"número do item: "

ultima_parte_item

Text that follows the item (the ending key).

"Descrição"

primeira_parte_molde

Text that precedes the mold quantity.

"Quantidade: "

delimitador

Character that indicates no mold is present.

"/"

codigo_maquina

Dictionary of codes present in the PDF and their respective machine names (which must match the 'Máquina abrev.' column in your Excel database).

{'20/22': '20/22', ...}

🚀 How to Use
Execute the script:

python <your_script_file_name>.py

Enter the WO Date: Input the date that will be printed on the header.

Select the PDF: Click "Selecionar PDF" (Select PDF) and choose the Work Order file to be processed.

Select the Database: Click "Selecionar XLSX" (Select XLSX) and choose the Excel spreadsheet containing the Peso conjunto (Combined Weight), Mat. Abrev. (Material Abbreviation), and Fig (Figures) information, based on the Part number and Máquina abrev. (Machine Abbreviation) columns.

Generate: Click the "Gerar" (Generate) button. The program will process the file and save the new PDF with the inserted header in the execution directory, with the default name PDF_gerado.pdf.

📑 Database Structure (XLSX)
The script requires the Excel spreadsheet to have columns with the following exact names:

Part number

Máquina abrev.

Fig

Peso conjunto

Mat. Abrev.