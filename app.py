from flask import Flask, request, render_template, send_file
from logic import generate_word_doc, generate_powerpoint_presentation
import io
import os

app = Flask(__name__)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate_document():
    text = request.form.get('text', '')
    doc_type = request.form.get('type', 'word')  # 'word' or 'ppt'
    margin = request.form.get('margin', 'normal') # 'narrow', 'normal', 'wide'
    
    if not text.strip():
        return "No text provided", 400
    
    try:
        if doc_type == 'word':
            doc = generate_word_doc(text, margin=margin)
            # Save to BytesIO for sending
            output = io.BytesIO()
            doc.save(output)
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name='document.docx',
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
        elif doc_type == 'ppt':
            prs = generate_powerpoint_presentation(text, margin=margin)
            # Save to BytesIO for sending
            output = io.BytesIO()
            prs.save(output)
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name='presentation.pptx',
                mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
            )
        elif doc_type == 'html':
            from logic import TextBeautifier
            beautifier = TextBeautifier()
            html_content = beautifier.generate_full_html(text, margin_type=margin)
            
            output = io.BytesIO()
            output.write(html_content.encode('utf-8'))
            output.seek(0)
            
            return send_file(
                output,
                as_attachment=True,
                download_name='document.html',
                mimetype='text/html'
            )
        else:
            return "Invalid document type", 400
    
    except Exception as e:
        app.logger.error(f"Error generating document: {str(e)}")
        return f"Error generating document: {str(e)}", 500

@app.route('/preview', methods=['POST'])
def preview_document():
    text = request.form.get('text', '')
    doc_type = request.form.get('type', 'word')  # 'word' or 'ppt'
    margin = request.form.get('margin', 'normal')
    
    if not text.strip():
        return "No text provided", 400
    
    try:
        from logic import TextBeautifier
        beautifier = TextBeautifier()
        
        if doc_type == 'html':
            return beautifier.generate_full_html(text, margin_type=margin)
        else:
            html_preview = beautifier.generate_html(text, doc_type, margin_type=margin)
            return html_preview
    
    except Exception as e:
        app.logger.error(f"Error generating preview: {str(e)}")
        return f"Error generating preview: {str(e)}", 500

if __name__ == '__main__':
    app.run(debug=True)