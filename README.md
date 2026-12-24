# asksankar-Py-Script-for-USE-TO-EXTRACT-STUDENT-DETAILS-REQUIRED-FROM-THE-11 MARK SHEET-12 MARK SHEET-COMMUNITY-TC-ADHAAR-DOCUMENTS
TO EXTRACT STUDENT DETAILS REQUIRED FROM THE 11,12,COMMUNITY, TC FROM IMAGE OR PDF WITH FOLDER HAVING SUBFOLDERS IN STUDENTS NAME 
PY SCRIPT FOR USE IN PYTHON 3.14.X VERSION
INSTALL DEPENDENCIES
ADD A FOLDER THAT CONTAINS ALL STUDENTS IN SEPARATE FOLDER
ADD IMAGE OR PDF FILES SCANNED DOC OF 10,11,12,TC,COMMUNITY, ADHAAR ETC, INSIDE THE SUBFOLDER HAVING STUDENT NAME AS FILE NAME
EXTRAT STORE IN EXCEL AND CORRECTION NEEDED HERE AND THERE
ITS A FAST DOC READING PY SCRIPT FINISHES IN 5 MIN FOR 100 STUDENTS
ENJOY
DEPENDENCIES ARE LISTED BELOW 
**1. Required Python Libraries (Install via pip)
Open Windows Command Prompt and run this single command using your Python 3.14 interpreter to install all required third-party packages:
"C:\Users\XXXXXXXX \AppData\Local\Python\pythoncore-3.14-64\python.exe" -m pip install pymupdf pillow pytesseract python-docx pandas openpyxl
(Alternative: If Python is already added to your Windows System PATH, you can simply run pip install pymupdf pillow pytesseract python-docx pandas openpyxl).
Package Name	Import in Script	Purpose
pymupdf	import fitz	Reads digital PDF text and renders scanned PDF pages at 250 DPI
pillow	from PIL import Image, ImageOps	Opens image files (.jpg, .png, .webp, etc.) and crops/scales the top-right serial box
pytesseract	import pytesseract	Python wrapper that sends images to the Tesseract OCR engine
python-docx	import docx	Extracts paragraphs and table cells from .docx Word files
pandas	import pandas as pd	Organizes all extracted student rows into the 27-column table
openpyxl	(Used by pandas.to_excel)	Writes the final .xlsx Excel workbook
2. Optional Windows Package (For Legacy .doc Files)
If any student folder contains legacy .doc files (Word 97–2003 format) and Microsoft Word is installed on your PC, install pywin32:
"C:\Users\XXXXXXXXXXXX\AppData\Local\Python\pythoncore-3.14-64\python.exe" -m pip install pywin32
(If you only process .pdf, .jpg, .jpeg, .png, or .docx files, you can skip pywin32).
3. External System Requirement & Script Line Check
•	Tesseract-OCR Engine: Must be installed on Windows at C:\Program Files\Tesseract-OCR\tesseract.exe.
•	Verify Line 17 in Your Script: In your submitted script, line 17 is currently commented out. If Tesseract is not in your Windows System PATH, remove the # symbol on line 17 so Python can locate the executable:
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
Built-in Python Standard Libraries (No Installation Needed):
os, difflib, multiprocessing, concurrent.futures, re, threading, and tkinter come pre-installed with Python 3.14.**
