from flask import Flask, request, send_file, render_template
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
import fitz  # PyMuPDF
import os
import io
import tempfile
import uuid

app = Flask(__name__)

@app.route('/convert', methods=['POST'])
def convert_pdf_to_pptx():
    # Get the uploaded PDF file
    pdf_file = request.files['file']
    
    # Create temporary directory for processing
    with tempfile.TemporaryDirectory() as temp_dir:
        # Save uploaded PDF temporarily
        pdf_path = os.path.join(temp_dir, f"{uuid.uuid4()}.pdf")
        pdf_file.save(pdf_path)
        
        # Open PDF with PyMuPDF
        pdf_document = fitz.open(pdf_path)
        zoom = 2.0  # Quality setting
        mat = fitz.Matrix(zoom, zoom)
        
        # Create PowerPoint presentation
        prs = Presentation()
        
        # Remove default blank slide
        if len(prs.slides) > 0:
            xml_slides = prs.slides._sldIdLst
            slides = list(xml_slides)
            for slide in slides:
                xml_slides.remove(slide)
        
        # Set slide dimensions (widescreen 16:9)
        prs.slide_width = Inches(13.33)
        prs.slide_height = Inches(7.5)
        
        # Convert each page to image and add to presentation
        for page_num in range(len(pdf_document)):
            page = pdf_document[page_num]
            pix = page.get_pixmap(matrix=mat)
            
            # Convert to PIL Image
            img_data = pix.tobytes("png")
            img = Image.open(io.BytesIO(img_data))
            
            # Save image temporarily
            img_path = os.path.join(temp_dir, f"page_{page_num}.png")
            img.save(img_path, "PNG")
            
            # Add blank slide
            blank_layout = prs.slide_layouts[6]
            slide = prs.slides.add_slide(blank_layout)
            
            # Get image dimensions
            img_width, img_height = img.size
            
            # Calculate scaling to fit slide
            slide_width_inches = prs.slide_width.inches
            slide_height_inches = prs.slide_height.inches
            img_width_inches = img_width / 96
            img_height_inches = img_height / 96
            
            width_scale = slide_width_inches / img_width_inches
            height_scale = slide_height_inches / img_height_inches
            scale = min(width_scale, height_scale)
            
            scaled_width = img_width_inches * scale
            scaled_height = img_height_inches * scale
            
            # Center the image
            left = Inches((slide_width_inches - scaled_width) / 2)
            top = Inches((slide_height_inches - scaled_height) / 2)
            
            # Add image to slide
            slide.shapes.add_picture(
                img_path,
                left,
                top,
                width=Inches(scaled_width),
                height=Inches(scaled_height)
            )
        
        pdf_document.close()
        
        # Save presentation to memory
        pptx_buffer = io.BytesIO()
        prs.save(pptx_buffer)
        pptx_buffer.seek(0)
        
        # Return the file
        return send_file(
            pptx_buffer,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
            as_attachment=True,
            download_name='converted.pptx'
        )

@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5001)