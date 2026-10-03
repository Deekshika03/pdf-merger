from flask import Flask, render_template, request, jsonify, send_file
import PyPDF2
import os
import uuid
from datetime import datetime
from werkzeug.utils import secure_filename
import subprocess
import shutil
from pdf2docx import Converter
import fitz
from PIL import Image
import pypandoc
import openpyxl
import csv
import json
import markdown
from docx2pdf import convert as docx2pdf_convert
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.colors import HexColor
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import io

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'output'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['MAX_COMPRESS_SIZE'] = 500 * 1024  # 500KB max for compression

COMPRESSION_SETTINGS = {
    'high': '/screen',        # High compression, lower quality
    'moderate': '/ebook',     # Moderate compression
    'low': '/prepress'        # Low compression, high quality
}

# Create directories if they don't exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/compressor')
def compressor():
    return render_template('compressor.html')

@app.route('/upload', methods=['POST'])
def upload_pdfs():
    if 'pdfs' not in request.files:
        return jsonify({'status': 'error', 'message': 'No files uploaded'})
    
    files = request.files.getlist('pdfs')
    uploaded_files = []
    
    for file in files:
        if file and file.filename.endswith('.pdf'):
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(filepath)
            uploaded_files.append(filename)
    
    return jsonify({
        'status': 'success', 
        'message': f'{len(uploaded_files)} PDFs uploaded',
        'files': uploaded_files
    })

@app.route('/merge', methods=['POST'])
def merge_pdfs():
    try:
        if 'pdfs' not in request.files:
            return jsonify({'status': 'error', 'message': 'No files provided'})
        
        files = request.files.getlist('pdfs')
        if len(files) < 2:
            return jsonify({'status': 'error', 'message': 'At least 2 PDFs required'})
        
        # Create PDF merger
        merger = PyPDF2.PdfMerger()
        
        # Add each PDF to merger
        for file in files:
            if file and file.filename.endswith('.pdf'):
                merger.append(file)
        
        # Generate smart default filename with date
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        merged_filename = f'merged_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], merged_filename)
        
        # Write merged PDF
        with open(output_path, 'wb') as output_file:
            merger.write(output_file)
        
        merger.close()
        
        return jsonify({
            'status': 'success',
            'message': 'PDFs merged successfully!',
            'filename': merged_filename
        })
        
    except Exception as e:
        return jsonify({
            'status': 'error',
            'message': f'Merge failed: {str(e)}'
        })

@app.route('/download/<filename>')
def download_file(filename):
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if os.path.exists(file_path):
            return send_file(file_path, as_attachment=True, download_name=filename)
        else:
            return jsonify({'status': 'error', 'message': 'File not found'}), 404
    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500

@app.route('/compress', methods=['POST'])
def compress_pdf():
    try:
        if 'pdf' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})
        
        file = request.files['pdf']
        if not file or not file.filename.endswith('.pdf'):
            return jsonify({'status': 'error', 'message': 'Invalid file type. Only PDF allowed'})
        
        # Get compression level
        level = request.form.get('level', 'moderate')
        if level not in COMPRESSION_SETTINGS:
            level = 'moderate'
        
        # Save uploaded file
        filename = secure_filename(file.filename)
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'temp_{uuid.uuid4().hex}_{filename}')
        file.save(input_path)
        
        # Get file size for stats
        file_size = os.path.getsize(input_path)
        
        # Generate output filename
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'compressed_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        
        # Compress using Ghostscript
        gs_command = [
            'gs',
            '-sDEVICE=pdfwrite',
            '-dCompatibilityLevel=1.4',
            f'-dPDFSETTINGS={COMPRESSION_SETTINGS[level]}',
            '-dNOPAUSE',
            '-dQUIET',
            '-dBATCH',
            f'-sOutputFile={output_path}',
            input_path
        ]
        
        result = subprocess.run(gs_command, capture_output=True, text=True, timeout=60)
        
        # Clean up input file
        os.remove(input_path)
        
        if result.returncode != 0:
            return jsonify({'status': 'error', 'message': 'Compression failed. Ensure Ghostscript is installed'})
        
        # Calculate compression ratio
        original_size = file_size / (1024 * 1024)
        compressed_size = os.path.getsize(output_path) / (1024 * 1024)
        ratio = ((file_size - os.path.getsize(output_path)) / file_size) * 100
        
        return jsonify({
            'status': 'success',
            'message': 'PDF compressed successfully!',
            'filename': output_filename,
            'original_size': f'{original_size:.2f} MB',
            'compressed_size': f'{compressed_size:.2f} MB',
            'reduction': f'{ratio:.1f}%'
        })
        
    except subprocess.TimeoutExpired:
        if os.path.exists(input_path):
            os.remove(input_path)
        return jsonify({'status': 'error', 'message': 'Compression timeout'})
    except Exception as e:
        if 'input_path' in locals() and os.path.exists(input_path):
            os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Compression failed: {str(e)}'})

@app.route('/extension-changer')
def extension_changer():
    return render_template('extension_changer.html')

@app.route('/word-to-pdf')
def word_to_pdf():
    return render_template('word_to_pdf.html')

@app.route('/convert-word', methods=['POST'])
def convert_word():
    input_path = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})
        file = request.files['file']
        if not file or not file.filename:
            return jsonify({'status': 'error', 'message': 'Invalid file'})
        ext = file.filename.rsplit('.', 1)[-1].lower()
        if ext not in ('doc', 'docx'):
            return jsonify({'status': 'error', 'message': 'Only .doc and .docx files are accepted'})

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'word_{uid}_{original_name}')
        file.save(input_path)

        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        # macOS: use docx2pdf (uses Microsoft Word or LibreOffice via AppleScript)
        docx2pdf_convert(input_path, output_path)

        os.remove(input_path)
        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': 'Word document converted to PDF successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })
    except Exception as e:
        if input_path and os.path.exists(input_path):
            os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})


@app.route('/image-to-pdf')
def image_to_pdf():
    return render_template('image_to_pdf.html')

@app.route('/convert-images', methods=['POST'])
def convert_images():
    saved = []
    try:
        if 'files' not in request.files:
            return jsonify({'status': 'error', 'message': 'No files provided'})
        files = request.files.getlist('files')
        allowed = {'jpg', 'jpeg', 'png', 'bmp', 'tiff', 'tif', 'webp', 'gif'}
        images = []
        for file in files:
            ext = file.filename.rsplit('.', 1)[-1].lower() if '.' in file.filename else ''
            if ext not in allowed:
                continue
            p = os.path.join(app.config['UPLOAD_FOLDER'], f'img_{uuid.uuid4().hex}_{secure_filename(file.filename)}')
            file.save(p)
            saved.append(p)
            images.append(Image.open(p).convert('RGB'))

        if not images:
            return jsonify({'status': 'error', 'message': 'No valid image files provided'})

        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'images_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        images[0].save(output_path, save_all=True, append_images=images[1:])

        for p in saved:
            os.remove(p)

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': f'{len(images)} image(s) converted to PDF successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })
    except Exception as e:
        for p in saved:
            if os.path.exists(p): os.remove(p)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})

@app.route('/watermark')
def watermark():
    return render_template('watermark.html')

@app.route('/add-watermark', methods=['POST'])
def add_watermark():
    input_path = None
    wm_img_path = None
    try:
        if 'pdf' not in request.files:
            return jsonify({'status': 'error', 'message': 'No PDF provided'})

        file = request.files['pdf']
        if not file.filename.lower().endswith('.pdf'):
            return jsonify({'status': 'error', 'message': 'Only PDF files accepted'})

        wm_type     = request.form.get('wm_type', 'text')       # text | image
        wm_text     = request.form.get('wm_text', 'WATERMARK')
        wm_opacity  = float(request.form.get('wm_opacity', 0.3))
        wm_rotation = int(request.form.get('wm_rotation', 45))
        wm_size     = int(request.form.get('wm_size', 48))
        wm_color    = request.form.get('wm_color', '#FF0000')
        wm_position = request.form.get('wm_position', 'center')  # center | tile

        uid = uuid.uuid4().hex
        original_name = secure_filename(file.filename)
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'wm_{uid}_{original_name}')
        file.save(input_path)

        # Build watermark PDF in memory
        packet = io.BytesIO()
        src_pdf = fitz.open(input_path)
        first_page = src_pdf[0]
        pw, ph = first_page.rect.width, first_page.rect.height
        src_pdf.close()

        c = canvas.Canvas(packet, pagesize=(pw, ph))
        c.setFillColor(HexColor(wm_color), alpha=wm_opacity)

        if wm_type == 'text':
            c.setFont('Helvetica-Bold', wm_size)
            c.saveState()
            if wm_position == 'tile':
                step_x, step_y = pw / 3, ph / 3
                for xi in range(4):
                    for yi in range(4):
                        c.saveState()
                        c.translate(xi * step_x, yi * step_y)
                        c.rotate(wm_rotation)
                        c.drawCentredString(0, 0, wm_text)
                        c.restoreState()
            else:
                c.translate(pw / 2, ph / 2)
                c.rotate(wm_rotation)
                c.drawCentredString(0, 0, wm_text)
            c.restoreState()

        elif wm_type == 'image' and 'wm_image' in request.files:
            wm_img_file = request.files['wm_image']
            wm_img_path = os.path.join(app.config['UPLOAD_FOLDER'], f'wmimg_{uid}_{secure_filename(wm_img_file.filename)}')
            wm_img_file.save(wm_img_path)
            img_w, img_h = pw * 0.4, ph * 0.2
            if wm_position == 'tile':
                step_x, step_y = pw / 2, ph / 3
                for xi in range(3):
                    for yi in range(4):
                        c.saveState()
                        c.translate(xi * step_x + img_w / 2, yi * step_y + img_h / 2)
                        c.rotate(wm_rotation)
                        c.drawImage(wm_img_path, -img_w / 2, -img_h / 2, img_w, img_h, mask='auto')
                        c.restoreState()
            else:
                c.saveState()
                c.translate(pw / 2, ph / 2)
                c.rotate(wm_rotation)
                c.drawImage(wm_img_path, -img_w / 2, -img_h / 2, img_w, img_h, mask='auto')
                c.restoreState()

        c.save()
        packet.seek(0)

        # Merge watermark onto every page
        wm_reader = PyPDF2.PdfReader(packet)
        wm_page   = wm_reader.pages[0]
        reader    = PyPDF2.PdfReader(input_path)
        writer    = PyPDF2.PdfWriter()

        for page in reader.pages:
            page.merge_page(wm_page)
            writer.add_page(page)

        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        base = original_name.rsplit('.', 1)[0]
        output_filename = f'{base}_watermarked_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        with open(output_path, 'wb') as f:
            writer.write(f)

        os.remove(input_path)
        if wm_img_path and os.path.exists(wm_img_path):
            os.remove(wm_img_path)

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': f'Watermark added to {len(reader.pages)} page(s) successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })

    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        if wm_img_path and os.path.exists(wm_img_path): os.remove(wm_img_path)
        return jsonify({'status': 'error', 'message': f'Failed: {str(e)}'})


@app.route('/remove-watermark', methods=['POST'])
def remove_watermark():
    input_path = None
    try:
        if 'pdf' not in request.files:
            return jsonify({'status': 'error', 'message': 'No PDF provided'})

        file = request.files['pdf']
        if not file.filename.lower().endswith('.pdf'):
            return jsonify({'status': 'error', 'message': 'Only PDF files accepted'})

        uid = uuid.uuid4().hex
        original_name = secure_filename(file.filename)
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'rmwm_{uid}_{original_name}')
        file.save(input_path)

        doc = fitz.open(input_path)
        removed = 0
        for page in doc:
            # Remove all annotations (stamps, text annotations used as watermarks)
            annots = list(page.annots())
            for annot in annots:
                page.delete_annot(annot)
                removed += 1
            # Remove XObjects that are form-based watermarks
            for xref in page.get_xobjects():
                try:
                    xobj = doc.xref_object(xref[0])
                    if '/Watermark' in xobj or '/watermark' in xobj.lower():
                        page.delete_widget(xref[0])
                        removed += 1
                except Exception:
                    pass

        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        base = original_name.rsplit('.', 1)[0]
        output_filename = f'{base}_clean_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        doc.save(output_path, garbage=4, deflate=True)
        doc.close()
        os.remove(input_path)

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': f'Watermark removal attempted. {removed} annotation(s) removed.',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })

    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Failed: {str(e)}'})


@app.route('/key-to-ppt')
def key_to_ppt():
    return render_template('key_to_ppt.html')

@app.route('/convert-key', methods=['POST'])
def convert_key():
    input_path = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})

        file = request.files['file']
        if not file or not file.filename.lower().endswith('.key'):
            return jsonify({'status': 'error', 'message': 'Only .key (Keynote) files are accepted'})

        target = request.form.get('target', 'pptx').lower()
        if target not in ('ppt', 'pptx'):
            target = 'pptx'

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'key_{uid}_{original_name}')
        file.save(input_path)

        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.{target}'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        # Use AppleScript to automate Keynote export
        pptx_format = 'Microsoft PowerPoint'
        script = f'''
        tell application "Keynote"
            set theDoc to open POSIX file "{input_path}"
            export theDoc to POSIX file "{output_path}" as {pptx_format}
            close theDoc saving no
        end tell
        '''
        result = subprocess.run(['osascript', '-e', script],
                                capture_output=True, text=True, timeout=120)

        os.remove(input_path)

        if result.returncode != 0 or not os.path.exists(output_path):
            return jsonify({'status': 'error',
                            'message': f'Conversion failed. Ensure Apple Keynote is installed.\n{result.stderr.strip()}'})

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': f'Keynote converted to .{target.upper()} successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })

    except Exception as e:
        if input_path and os.path.exists(input_path):
            os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})


@app.route('/pages-to-pdf')
def pages_to_pdf():
    return render_template('pages_to_pdf.html')

@app.route('/convert-pages', methods=['POST'])
def convert_pages():
    input_path = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})

        file = request.files['file']
        if not file or not file.filename.lower().endswith('.pages'):
            return jsonify({'status': 'error', 'message': 'Invalid file. Only .pages files are accepted'})

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'pages_{uid}_{original_name}')
        file.save(input_path)

        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        base = original_name.rsplit('.', 1)[0]
        output_filename = f'{base}_{date_str}.pdf'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        # Method 1: macOS sips / textutil via AppleScript (most reliable)
        script = f'''
        tell application "Pages"
            set theDoc to open POSIX file "{input_path}"
            export theDoc to POSIX file "{output_path}" as PDF
            close theDoc saving no
        end tell
        '''
        result = subprocess.run(['osascript', '-e', script],
                                capture_output=True, text=True, timeout=60)

        # Method 2: fallback — extract embedded PDF preview from .pages ZIP
        if result.returncode != 0 or not os.path.exists(output_path):
            import zipfile
            with zipfile.ZipFile(input_path, 'r') as z:
                preview_names = [n for n in z.namelist()
                                 if n.lower().endswith('.pdf') or 'preview' in n.lower()]
                if not preview_names:
                    # Try QuickLook thumbnail as last resort
                    ql_result = subprocess.run(
                        ['qlmanage', '-p', input_path, '-o',
                         app.config['UPLOAD_FOLDER']],
                        capture_output=True, timeout=30
                    )
                    ql_pdf = input_path + '.pdf'
                    if os.path.exists(ql_pdf):
                        shutil.move(ql_pdf, output_path)
                    else:
                        os.remove(input_path)
                        return jsonify({'status': 'error',
                                        'message': 'Could not convert. Ensure Apple Pages is installed or the file contains a PDF preview.'})
                else:
                    with z.open(preview_names[0]) as src, open(output_path, 'wb') as dst:
                        shutil.copyfileobj(src, dst)

        os.remove(input_path)
        file_size = os.path.getsize(output_path) / 1024

        return jsonify({
            'status': 'success',
            'message': 'Pages file converted to PDF successfully!',
            'filename': output_filename,
            'size': f'{file_size:.1f} KB'
        })

    except Exception as e:
        if input_path and os.path.exists(input_path):
            os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})

# ── Supported conversion map ──────────────────────────────────────────────────
CONVERT_MAP = {
    # Documents
    'pdf':  ['docx', 'txt', 'html', 'jpg', 'png', 'epub'],
    'docx': ['pdf', 'txt', 'html', 'rtf', 'odt', 'epub', 'md'],
    'doc':  ['pdf', 'txt', 'html', 'rtf', 'odt', 'epub', 'md'],
    'rtf':  ['pdf', 'docx', 'txt', 'html', 'odt'],
    'txt':  ['pdf', 'docx', 'html', 'md', 'rtf'],
    'odt':  ['pdf', 'docx', 'txt', 'html', 'rtf'],
    'md':   ['pdf', 'docx', 'html', 'txt', 'rtf'],
    'tex':  ['pdf', 'docx', 'html', 'txt'],
    # Spreadsheets
    'xlsx': ['csv', 'tsv', 'json', 'html', 'ods'],
    'xls':  ['csv', 'tsv', 'json', 'html'],
    'csv':  ['xlsx', 'json', 'tsv', 'html'],
    'tsv':  ['csv', 'xlsx', 'json'],
    'json': ['csv', 'xlsx', 'html'],
    'ods':  ['xlsx', 'csv', 'html'],
    # Presentations
    'pptx': ['pdf', 'html', 'txt'],
    'ppt':  ['pdf', 'html', 'txt'],
    # Images
    'jpg':  ['png', 'pdf', 'bmp', 'tiff', 'webp', 'gif', 'ico'],
    'jpeg': ['png', 'pdf', 'bmp', 'tiff', 'webp', 'gif', 'ico'],
    'png':  ['jpg', 'pdf', 'bmp', 'tiff', 'webp', 'gif', 'ico'],
    'bmp':  ['jpg', 'png', 'pdf', 'tiff', 'webp'],
    'tiff': ['jpg', 'png', 'pdf', 'bmp', 'webp'],
    'tif':  ['jpg', 'png', 'pdf', 'bmp', 'webp'],
    'webp': ['jpg', 'png', 'pdf', 'bmp'],
    'gif':  ['jpg', 'png', 'pdf', 'webp'],
    'tga':  ['jpg', 'png', 'pdf', 'bmp'],
    'ico':  ['jpg', 'png', 'bmp'],
    # Vector
    'svg':  ['png', 'jpg', 'pdf'],
    # E-book & Web
    'epub': ['pdf', 'docx', 'txt', 'html'],
    'html': ['pdf', 'docx', 'txt', 'md'],
    'htm':  ['pdf', 'docx', 'txt', 'md'],
    # Fixed layout
    'ps':   ['pdf'],
}

IMAGE_EXTS = {'jpg','jpeg','png','bmp','tiff','tif','webp','gif','tga','ico'}
PANDOC_EXTS = {'docx','doc','rtf','txt','odt','md','tex','epub','html','htm','rst','pptx','ppt'}

def _pandoc_fmt(ext):
    return {'md': 'markdown', 'htm': 'html', 'tex': 'latex', 'doc': 'docx'}.get(ext, ext)

@app.route('/convert', methods=['POST'])
def convert_file():
    input_path = None
    output_path = None
    extra_files = []
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})

        file = request.files['file']
        target = request.form.get('target_format', '').lower().strip()
        if not file or not file.filename:
            return jsonify({'status': 'error', 'message': 'Invalid file'})

        original_name = secure_filename(file.filename)
        src_ext = original_name.rsplit('.', 1)[-1].lower() if '.' in original_name else ''
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'conv_{uid}_{original_name}')
        file.save(input_path)

        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.{target}'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        # ── Image → Image / PDF ───────────────────────────────────────────────
        if src_ext in IMAGE_EXTS and target in IMAGE_EXTS | {'pdf'}:
            img = Image.open(input_path).convert('RGBA' if target == 'png' else 'RGB')
            if target == 'pdf':
                img.convert('RGB').save(output_path, 'PDF')
            elif target == 'ico':
                img.save(output_path, sizes=[(256,256),(128,128),(64,64),(32,32),(16,16)])
            else:
                fmt_map = {'jpg': 'JPEG', 'jpeg': 'JPEG', 'tiff': 'TIFF', 'tif': 'TIFF',
                           'bmp': 'BMP', 'webp': 'WEBP', 'gif': 'GIF', 'png': 'PNG'}
                img.save(output_path, fmt_map.get(target, target.upper()))

        # ── SVG → raster / PDF ───────────────────────────────────────────────
        elif src_ext == 'svg':
            import cairosvg
            if target == 'pdf':
                cairosvg.svg2pdf(url=input_path, write_to=output_path)
            elif target == 'png':
                cairosvg.svg2png(url=input_path, write_to=output_path)
            elif target == 'jpg':
                tmp = output_path.replace('.jpg', '_tmp.png')
                cairosvg.svg2png(url=input_path, write_to=tmp)
                Image.open(tmp).convert('RGB').save(output_path, 'JPEG')
                os.remove(tmp)

        # ── PDF → DOCX ───────────────────────────────────────────────────────
        elif src_ext == 'pdf' and target == 'docx':
            cv = Converter(input_path)
            cv.convert(output_path)
            cv.close()

        # ── PDF → Images ─────────────────────────────────────────────────────
        elif src_ext == 'pdf' and target in ('jpg', 'png'):
            doc = fitz.open(input_path)
            img_paths = []
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=150)
                p = os.path.join(app.config['UPLOAD_FOLDER'], f'pg_{uid}_{i}.png')
                pix.save(p)
                img_paths.append(p)
                extra_files.append(p)
            doc.close()
            imgs = [Image.open(p).convert('RGB') for p in img_paths]
            combined = Image.new('RGB', (max(i.width for i in imgs), sum(i.height for i in imgs)), (255,255,255))
            y = 0
            for im in imgs:
                combined.paste(im, (0, y)); y += im.height
            combined.save(output_path, 'JPEG' if target == 'jpg' else 'PNG')

        # ── PDF → TXT ────────────────────────────────────────────────────────
        elif src_ext == 'pdf' and target == 'txt':
            doc = fitz.open(input_path)
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(''.join(page.get_text() for page in doc))
            doc.close()

        # ── PDF → HTML ───────────────────────────────────────────────────────
        elif src_ext == 'pdf' and target == 'html':
            doc = fitz.open(input_path)
            html = '<html><body>' + ''.join(f'<p>{page.get_text()}</p>' for page in doc) + '</body></html>'
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(html)
            doc.close()

        # ── PDF → EPUB ───────────────────────────────────────────────────────
        elif src_ext == 'pdf' and target == 'epub':
            doc = fitz.open(input_path)
            txt = ''.join(page.get_text() for page in doc)
            doc.close()
            tmp_txt = input_path + '.txt'
            with open(tmp_txt, 'w', encoding='utf-8') as f:
                f.write(txt)
            extra_files.append(tmp_txt)
            pypandoc.convert_file(tmp_txt, 'epub', outputfile=output_path)

        # ── PostScript → PDF ─────────────────────────────────────────────────
        elif src_ext == 'ps' and target == 'pdf':
            subprocess.run(['gs', '-sDEVICE=pdfwrite', '-dNOPAUSE', '-dBATCH', '-dQUIET',
                            f'-sOutputFile={output_path}', input_path], check=True, timeout=60)

        # ── Spreadsheet conversions ───────────────────────────────────────────
        elif src_ext in ('xlsx', 'xls') and target == 'csv':
            wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
            ws = wb.active
            with open(output_path, 'w', newline='', encoding='utf-8') as f:
                csv.writer(f).writerows(ws.iter_rows(values_only=True))

        elif src_ext in ('xlsx', 'xls') and target == 'tsv':
            wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
            ws = wb.active
            with open(output_path, 'w', newline='', encoding='utf-8') as f:
                csv.writer(f, delimiter='\t').writerows(ws.iter_rows(values_only=True))

        elif src_ext in ('xlsx', 'xls') and target == 'json':
            wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            headers = rows[0] if rows else []
            data = [dict(zip(headers, row)) for row in rows[1:]]
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=2, default=str)

        elif src_ext in ('xlsx', 'xls') and target == 'html':
            wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            html = '<table border="1">' + ''.join('<tr>' + ''.join(f'<td>{c}</td>' for c in r) + '</tr>' for r in rows) + '</table>'
            with open(output_path, 'w', encoding='utf-8') as f:
                f.write(html)

        elif src_ext in ('xlsx', 'xls') and target == 'ods':
            pypandoc.convert_file(input_path, 'odt', outputfile=output_path)

        elif src_ext == 'csv' and target in ('xlsx', 'json', 'tsv', 'html'):
            with open(input_path, 'r', encoding='utf-8') as f:
                rows = list(csv.reader(f))
            if target == 'xlsx':
                wb = openpyxl.Workbook()
                ws = wb.active
                for row in rows: ws.append(row)
                wb.save(output_path)
            elif target == 'json':
                headers = rows[0] if rows else []
                with open(output_path, 'w', encoding='utf-8') as f:
                    json.dump([dict(zip(headers, r)) for r in rows[1:]], f, indent=2)
            elif target == 'tsv':
                with open(output_path, 'w', newline='', encoding='utf-8') as f:
                    csv.writer(f, delimiter='\t').writerows(rows)
            elif target == 'html':
                html = '<table border="1">' + ''.join('<tr>' + ''.join(f'<td>{c}</td>' for c in r) + '</tr>' for r in rows) + '</table>'
                with open(output_path, 'w', encoding='utf-8') as f:
                    f.write(html)

        elif src_ext == 'json' and target in ('csv', 'xlsx', 'html'):
            with open(input_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            rows = [list(data[0].keys())] + [list(r.values()) for r in data] if isinstance(data, list) and data else []
            if target == 'csv':
                with open(output_path, 'w', newline='', encoding='utf-8') as f:
                    csv.writer(f).writerows(rows)
            elif target == 'xlsx':
                wb = openpyxl.Workbook()
                ws = wb.active
                for row in rows: ws.append(row)
                wb.save(output_path)
            elif target == 'html':
                html = '<table border="1">' + ''.join('<tr>' + ''.join(f'<td>{c}</td>' for c in r) + '</tr>' for r in rows) + '</table>'
                with open(output_path, 'w', encoding='utf-8') as f:
                    f.write(html)

        elif src_ext == 'tsv' and target in ('csv', 'xlsx', 'json'):
            with open(input_path, 'r', encoding='utf-8') as f:
                rows = list(csv.reader(f, delimiter='\t'))
            if target == 'csv':
                with open(output_path, 'w', newline='', encoding='utf-8') as f:
                    csv.writer(f).writerows(rows)
            elif target == 'xlsx':
                wb = openpyxl.Workbook()
                ws = wb.active
                for row in rows: ws.append(row)
                wb.save(output_path)
            elif target == 'json':
                headers = rows[0] if rows else []
                with open(output_path, 'w', encoding='utf-8') as f:
                    json.dump([dict(zip(headers, r)) for r in rows[1:]], f, indent=2)

        # ── Pandoc-based conversions (docs, presentations, ebooks) ────────────
        elif src_ext in PANDOC_EXTS and target in PANDOC_EXTS | {'pdf'}:
            from_fmt = _pandoc_fmt(src_ext)
            to_fmt   = _pandoc_fmt(target)
            if target == 'pdf':
                pypandoc.convert_file(input_path, 'pdf', outputfile=output_path,
                                      extra_args=['--pdf-engine=wkhtmltopdf'])
            else:
                pypandoc.convert_file(input_path, to_fmt, outputfile=output_path)

        else:
            os.remove(input_path)
            return jsonify({'status': 'error', 'message': f'.{src_ext} → .{target} conversion is not supported'})

        os.remove(input_path)
        for f in extra_files:
            if os.path.exists(f): os.remove(f)

        return jsonify({
            'status': 'success',
            'message': f'Converted to .{target} successfully!',
            'filename': output_filename
        })

    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        if output_path and os.path.exists(output_path): os.remove(output_path)
        for f in extra_files:
            if os.path.exists(f): os.remove(f)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})

@app.route('/convert-ppt-to-key', methods=['POST'])
def convert_ppt_to_key():
    input_path = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})
        file = request.files['file']
        ext = file.filename.rsplit('.', 1)[-1].lower() if file and '.' in file.filename else ''
        if ext not in ('ppt', 'pptx'):
            return jsonify({'status': 'error', 'message': 'Only .ppt and .pptx files are accepted'})

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'ppt2key_{uid}_{original_name}')
        file.save(input_path)

        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.key'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        script = f'''
        tell application "Keynote"
            set theDoc to open POSIX file "{input_path}"
            export theDoc to POSIX file "{output_path}" as Keynote 09
            close theDoc saving no
        end tell
        '''
        result = subprocess.run(['osascript', '-e', script],
                                capture_output=True, text=True, timeout=120)

        os.remove(input_path)

        if result.returncode != 0 or not os.path.exists(output_path):
            return jsonify({'status': 'error',
                            'message': f'Conversion failed. Ensure Apple Keynote is installed.\n{result.stderr.strip()}'})

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': 'PowerPoint converted to Keynote successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })
    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})


@app.route('/convert-pdf-to-pages', methods=['POST'])
def convert_pdf_to_pages():
    input_path = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})
        file = request.files['file']
        if not file or not file.filename.lower().endswith('.pdf'):
            return jsonify({'status': 'error', 'message': 'Only PDF files are accepted'})

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'p2pages_{uid}_{original_name}')
        file.save(input_path)

        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.pages'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        script = f'''
        tell application "Pages"
            set theDoc to open POSIX file "{input_path}"
            export theDoc to POSIX file "{output_path}" as Pages 09
            close theDoc saving no
        end tell
        '''
        result = subprocess.run(['osascript', '-e', script],
                                capture_output=True, text=True, timeout=120)

        os.remove(input_path)

        if result.returncode != 0 or not os.path.exists(output_path):
            return jsonify({'status': 'error',
                            'message': f'Conversion failed. Ensure Apple Pages is installed.\n{result.stderr.strip()}'})

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': 'PDF converted to Pages successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })
    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})


@app.route('/rar-to-zip')
def rar_to_zip():
    return render_template('rar_to_zip.html')

@app.route('/convert-rar', methods=['POST'])
def convert_rar():
    input_path = None
    extract_dir = None
    try:
        if 'file' not in request.files:
            return jsonify({'status': 'error', 'message': 'No file provided'})
        file = request.files['file']
        if not file or not file.filename.lower().endswith('.rar'):
            return jsonify({'status': 'error', 'message': 'Only .rar files are accepted'})

        original_name = secure_filename(file.filename)
        uid = uuid.uuid4().hex
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], f'rar_{uid}_{original_name}')
        file.save(input_path)

        extract_dir = os.path.join(app.config['UPLOAD_FOLDER'], f'rar_ex_{uid}')
        os.makedirs(extract_dir, exist_ok=True)

        result = subprocess.run(
            ['unar', '-o', extract_dir, '-force-overwrite', input_path],
            capture_output=True, text=True, timeout=120
        )
        if result.returncode != 0:
            return jsonify({'status': 'error', 'message': 'Extraction failed. Ensure the RAR file is not password-protected.'})

        import zipfile
        base = original_name.rsplit('.', 1)[0]
        date_str = datetime.now().strftime('%Y%m%d_%H%M')
        output_filename = f'{base}_{date_str}.zip'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)

        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for root, _, files in os.walk(extract_dir):
                for fname in files:
                    fpath = os.path.join(root, fname)
                    zf.write(fpath, os.path.relpath(fpath, extract_dir))

        os.remove(input_path)
        shutil.rmtree(extract_dir)

        size = os.path.getsize(output_path) / 1024
        return jsonify({
            'status': 'success',
            'message': 'RAR converted to ZIP successfully!',
            'filename': output_filename,
            'size': f'{size:.1f} KB'
        })
    except Exception as e:
        if input_path and os.path.exists(input_path): os.remove(input_path)
        if extract_dir and os.path.exists(extract_dir): shutil.rmtree(extract_dir)
        return jsonify({'status': 'error', 'message': f'Conversion failed: {str(e)}'})

if __name__ == '__main__':
    app.run(debug=True, port=5001)