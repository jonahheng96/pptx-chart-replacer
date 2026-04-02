from flask import Flask, request, send_file
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
import requests
import io
import os

app = Flask(__name__)

API_KEY = os.environ.get('API_KEY', 'changeme')

@app.route('/health', methods=['GET'])
def health():
    return {'status': 'ok'}, 200

@app.route('/replace-charts', methods=['POST'])
def replace_charts():
    # Check API key
    provided_key = request.headers.get('X-API-Key')
    if provided_key != API_KEY:
        return {'error': 'Unauthorized'}, 401

    # Get PPTX file from request
    if 'pptx' not in request.files:
        return {'error': 'Missing pptx file'}, 400

    pptx_file = request.files['pptx']
    bar_chart_url = request.form.get('bar_chart_url')
    ring_chart_url = request.form.get('ring_chart_url')

    if not bar_chart_url or not ring_chart_url:
        return {'error': 'Missing bar_chart_url or ring_chart_url'}, 400

    # Load the PPTX
    pptx_bytes = io.BytesIO(pptx_file.read())
    prs = Presentation(pptx_bytes)

    # Download chart images
    bar_response = requests.get(bar_chart_url, timeout=30)
    ring_response = requests.get(ring_chart_url, timeout=30)

    if bar_response.status_code != 200:
        return {'error': 'Failed to download bar chart image'}, 400
    if ring_response.status_code != 200:
        return {'error': 'Failed to download ring chart image'}, 400

    bar_image = io.BytesIO(bar_response.content)
    ring_image = io.BytesIO(ring_response.content)

    # Get slide dimensions
    slide_width = prs.slide_width
    slide_height = prs.slide_height

    def replace_slide_with_image(slide, image_bytes):
        # Remove all existing shapes from the slide
        sp_tree = slide.shapes._spTree
        for shape in slide.shapes:
            sp = shape._element
            sp_tree.remove(sp)

        # Set slide background to dark navy #1a1a2e
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0x1a, 0x1a, 0x2e)

        # Add image to fill the entire slide
        image_bytes.seek(0)
        slide.shapes.add_picture(
            image_bytes,
            left=0,
            top=0,
            width=slide_width,
            height=slide_height
        )

    # Replace slide 3 (index 2) with bar chart
    if len(prs.slides) >= 3:
        replace_slide_with_image(prs.slides[2], bar_image)

    # Replace slide 4 (index 3) with ring chart
    if len(prs.slides) >= 4:
        replace_slide_with_image(prs.slides[3], ring_image)

    # Save modified PPTX
    output = io.BytesIO()
    prs.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
        as_attachment=True,
        download_name='report_final.pptx'
    )

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
