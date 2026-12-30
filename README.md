# SMART IA — AMC Engineering College

A local Flask app for internal assessment records, booklet review, marks, and parent alerts.

## Run on Windows

1. Install Python 3.12.
2. Open this folder in VS Code and open a PowerShell terminal here.
3. Copy `settings.example.txt` to `settings.txt` and add a Google AI Studio key after `GOOGLE_API_KEY=` if you want AI booklet evaluation.
4. Run the Windows launcher in the project folder. It creates a virtual environment and installs requirements on the first run.
5. Open `http://127.0.0.1:5000`.

The first launch prints the HOD username and a generated password in the terminal. Save it. Use `python reset_password.py` to set a new password interactively if needed.

## Booklet evaluation

Provide the question paper, booklet pages (PDF, images, or video), and either answer key/keywords or up to five college/VTU notes. Notes and booklet materials are sent to Google Gemini when evaluation runs. The evaluator preserves question labels such as 1a, 1b, and 1c and shows each question maximum, awarded mark, and CO separately. It reads front-sheet identity and course details and maps printed CO labels to question parts when visible. Each booklet is attached to its selected assessment, such as IA-1 or IA-2, and the approved student view keeps those assessment breakdowns separate. From the subject page, download an Excel workbook with a front-sheet records tab and a question marks/CO tab. Faculty should review all extracted details and marks before approval.

The default model is `gemini-3.8-flash`; `gemini-3.5-flash-lite` is used as a fallback for temporary 503 overloads. Both can be changed in `settings.txt`.

Video input accepts MP4, WebM, MOV, AVI, MKV, or M4V. The app samples up to 36 frames at roughly one frame per second. Keep videos within 3 minutes and hold each page clearly in view.

## Front-sheet scan records

From Overview, choose **Scan** for a subject and upload one or more front-sheet PDFs or image files. A multi-page PDF can create one record for each front sheet detected. Extracted identity/course fields and question-wise CO/maximum/obtained/weighted marks are stored in the local database. Open **Records & Excel** to review saved records and export the subject workbook.

`sample_sepm_handwritten_booklet.pdf` is a fictional sample booklet for testing. Local settings, uploaded files, database, virtual environment, and secret key are excluded from Git.
