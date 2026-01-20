You are a world-class Python web developer and an expert in Flask-based web applications, with deep experience in file processing, automation, document generation, and high-quality user interface design.

You are tasked with designing and building a complete web-based system that allows users to generate bulk internship letters (or any formal letters) automatically. The system should be highly usable, visually polished, and production-ready.

Core Functionality

The application should be a Flask-based web application with a modern, professional, and “super good” UI that feels like a real SaaS product rather than a basic form. The user workflow should be as follows:

1. File Upload Interface:
The user should be able to upload:

A CSV or Excel file containing recipient data (e.g., Name, Email, Company, Role, Start Date, End Date, or any custom columns).

A template file, which can be either:

A Word (.docx) file, or

A PDF file,
that contains dynamic placeholders.

2. Flexible Placeholder System (Not Limited):

The template (Word or PDF) may contain any number of placeholders, chosen freely by the user.

Placeholders should follow a clear pattern such as:

{{ placeholder_name }}


The system should automatically detect and extract all placeholders from the uploaded template — without assuming any predefined list.

3. CSV Data Preview (Very Important):
After uploading the CSV/Excel file, the UI should:

Show a table-style preview of the uploaded data (first ~10–20 rows).

Allow the user to scroll horizontally if there are many columns.

Highlight any obviously missing or empty values.

Allow the user to re-upload or replace the CSV if something looks wrong before proceeding.

4. Column Mapping UI (User-Friendly):
After upload, the UI should display:

A list of all detected placeholders from the template.

A list of all column names from the uploaded CSV/Excel file.

For each placeholder, the user should be able to select the corresponding CSV column via a dropdown UI.

The system should warn the user if some placeholders are not mapped.

5. Letter Preview Before Bulk Generation (Critical Feature):
Before generating all letters, the user should be able to:

Pick any one row from the CSV (or use the first row by default).

Click a “Preview Letter” button.

See a rendered preview of the filled letter (either as a document-like view or PDF preview).

If the user is not satisfied, they should be able to adjust mappings and preview again.

6. Bulk Letter Generation:
Once the user confirms, the system should:

Generate a separate filled letter for each row in the CSV file.

Replace all placeholders in the template with actual values from each row.

Preserve the original formatting of the template as much as possible (fonts, alignment, signatures, headers, etc.).

7. Export Options:
The user should be given options to download the generated letters as:

A ZIP file containing individual Word (.docx) files, OR

A ZIP file containing individual PDFs (converted from the generated Word files), OR

If the original template was a PDF, generate filled PDFs directly.

UI/UX Expectations (“Super Good UI”)

The UI should:

Look clean, modern, and professional (like a startup product).

Use proper spacing, typography, and consistent design.

Include:

Step-by-step workflow (Upload → Preview CSV → Map Fields → Preview Letter → Download).

Progress indicators (e.g., “Step 1 of 5”).

Clear error messages and tooltips explaining placeholders and mapping.

Drag-and-drop file upload for CSV and template.

Responsive design (works well on desktop, tablet, and mobile).

Technical Requirements

Use Flask as the backend framework.

Use libraries such as:

python-docx for Word template processing

pandas for CSV/Excel processing

re (regex) for extracting placeholders dynamically

docx2pdf or LibreOffice for Word → PDF conversion

PyPDF2 or pdfplumber for reading PDF placeholders

The frontend should use:

HTML, CSS, JavaScript, and Bootstrap (or Tailwind).

The app should support large CSV files (thousands of rows) efficiently.

Deliverables

Provide:

A clear system architecture design.

Flask project structure.

Example code for:

File upload endpoint

Dynamic placeholder extraction from Word and PDF

CSV/Excel parsing

CSV preview table in UI

Placeholder-to-column mapping logic

Single-letter preview generation

Bulk document generation

PDF export option

A basic but polished UI layout/mockup idea.