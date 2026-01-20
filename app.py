from flask import Flask, render_template, request, jsonify, send_file
import os
import pandas as pd
from werkzeug.utils import secure_filename
from utils.extraction import extract_placeholders_docx, extract_placeholders_pdf
from utils.generation import generate_bulk_docs, generate_preview
from utils.file_utils import allowed_file, save_file
import shutil

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max

# Ensure directories exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    if 'template' not in request.files or 'data' not in request.files:
        return jsonify({'error': 'Missing files'}), 400
    
    template_file = request.files['template']
    data_file = request.files['data']
    
    if template_file.filename == '' or data_file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
        
    if not (allowed_file(template_file.filename, ['docx', 'pdf']) and 
            allowed_file(data_file.filename, ['csv', 'xlsx', 'xls'])):
        return jsonify({'error': 'Invalid file type'}), 400

    # Clean uploads folder for new session (simple approach for now)
    # In a real multiple-user app, we'd use session IDs or temp dirs
    for f in os.listdir(app.config['UPLOAD_FOLDER']):
        os.remove(os.path.join(app.config['UPLOAD_FOLDER'], f))

    template_path = save_file(template_file, app.config['UPLOAD_FOLDER'])
    data_path = save_file(data_file, app.config['UPLOAD_FOLDER'])
    
    return jsonify({
        'message': 'Files uploaded successfully',
        'template_path': template_path,
        'data_path': data_path
    })

@app.route('/analyze_template', methods=['POST'])
def analyze():
    data = request.json
    template_path = data.get('template_path')
    
    if not template_path or not os.path.exists(template_path):
        return jsonify({'error': 'Template not found'}), 404
        
    ext = template_path.rsplit('.', 1)[1].lower()
    placeholders = []
    
    try:
        if ext == 'docx':
            placeholders = extract_placeholders_docx(template_path)
        elif ext == 'pdf':
            placeholders = extract_placeholders_pdf(template_path)
    except Exception as e:
        return jsonify({'error': str(e)}), 500
        
    return jsonify({'placeholders': list(placeholders)})

@app.route('/preview_data', methods=['POST'])
def preview_data():
    data = request.json
    data_path = data.get('data_path')
    
    if not data_path or not os.path.exists(data_path):
        return jsonify({'error': 'Data file not found'}), 404
        
    try:
        if data_path.endswith('.csv'):
            df = pd.read_csv(data_path)
        else:
            df = pd.read_excel(data_path)
            
        # Replace NaN with empty string
        df = df.fillna('')
        
        # Get columns and rows (limit to 2000 for performance)
        columns = df.columns.tolist()
        rows = df.head(2000).to_dict('records')
        
        return jsonify({
            'columns': columns,
            'rows': rows,
            'total_rows': len(df)
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/generate_bulk', methods=['POST'])
def generate_bulk():
    data = request.json
    template_path = data.get('template_path')
    data_path = data.get('data_path')
    mapping = data.get('mapping')
    filename_column = data.get('filename_column')
    selected_indices = data.get('selected_indices') # List of integers
    
    if not (template_path and data_path and mapping):
        return jsonify({'error': 'Missing required data'}), 400
        
    # Read all data
    if data_path.endswith('.csv'):
        df = pd.read_csv(data_path)
    else:
        df = pd.read_excel(data_path)
    
    df = df.fillna('')
    
    # Filter by selected indices if provided
    if selected_indices is not None and isinstance(selected_indices, list):
        # selected_indices comes from specific rows in the UI. 
        # If UI shows first 2000 rows, these indices correspond to those.
        # Assuming frontend passes valid 0-based indices.
        try:
            df = df.iloc[selected_indices]
        except IndexError:
            pass # Or handle error. Pandas ignores out of bounds usually or errors? iloc raises IndexError.

    all_data = df.to_dict('records')
    
    # Generate files (Always Docx now)
    generated_files = generate_bulk_docs(template_path, mapping, all_data, app.config['OUTPUT_FOLDER'], filename_column)
    
    # Zip them
    zip_filename = "bulk_letters.zip"
    zip_path = os.path.join(app.config['OUTPUT_FOLDER'], zip_filename)
    
    import zipfile
    with zipfile.ZipFile(zip_path, 'w') as zipf:
        for file in generated_files:
            zipf.write(file, os.path.basename(file))
            
    return jsonify({'download_url': f'/download/{zip_filename}'})

@app.route('/download/<filename>')
def download_file(filename):
    return send_file(os.path.join(app.config['OUTPUT_FOLDER'], filename), as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)
