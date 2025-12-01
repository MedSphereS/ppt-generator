from flask import Flask, request, jsonify, send_file
import json
import os
import tempfile
import requests
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from PIL import Image
import uuid
import logging
import time
from functools import wraps
from io import BytesIO

# Configure detailed logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - [%(filename)s:%(lineno)d] - %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler('ppt_api.log')
    ]
)
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['SEND_FILE_MAX_AGE_DEFAULT'] = 300  # 5 minutes cache
app.config['PERMANENT_SESSION_LIFETIME'] = 1800  # 30 minutes

# Configure for longer request processing
import signal
signal.alarm(0)  # Disable any existing alarms

# Request logging middleware
@app.before_request
def log_request():
    """Log incoming requests"""
    request_id = str(uuid.uuid4())[:8]
    request.request_id = request_id
    request.start_time = time.time()
    
    logger.info(f"[{request_id}] === INCOMING REQUEST ===")
    logger.info(f"[{request_id}] Method: {request.method}")
    logger.info(f"[{request_id}] URL: {request.url}")
    logger.info(f"[{request_id}] Remote Address: {request.remote_addr}")
    logger.info(f"[{request_id}] User Agent: {request.headers.get('User-Agent', 'Unknown')}")
    logger.info(f"[{request_id}] Content Type: {request.headers.get('Content-Type', 'None')}")
    
    if request.method == 'POST' and request.is_json:
        try:
            data = request.get_json()
            log_data = {}
            for key, value in data.items():
                if isinstance(value, str) and len(value) > 100:
                    log_data[key] = value[:100] + "..." + value[-20:]
                else:
                    log_data[key] = value
            logger.info(f"[{request_id}] Request Data: {log_data}")
        except Exception as e:
            logger.warning(f"[{request_id}] Could not parse request JSON: {e}")

@app.after_request
def log_response(response):
    """Log outgoing responses"""
    request_id = getattr(request, 'request_id', 'unknown')
    start_time = getattr(request, 'start_time', time.time())
    processing_time = time.time() - start_time
    
    logger.info(f"[{request_id}] === OUTGOING RESPONSE ===")
    logger.info(f"[{request_id}] Status Code: {response.status_code}")
    logger.info(f"[{request_id}] Content Type: {response.content_type}")
    logger.info(f"[{request_id}] Content Length: {response.content_length or 'Unknown'}")
    logger.info(f"[{request_id}] Processing Time: {processing_time:.2f}s")
    
    if response.content_type and 'application/json' in response.content_type:
        try:
            if response.content_length and response.content_length < 1000:
                logger.info(f"[{request_id}] Response Data: {response.get_data(as_text=True)}")
            else:
                logger.info(f"[{request_id}] Response Data: [Large JSON response]")
        except Exception as e:
            logger.warning(f"[{request_id}] Could not log response data: {e}")
    elif response.content_type and 'application/vnd.openxmlformats' in response.content_type:
        logger.info(f"[{request_id}] Response Data: [PowerPoint file - {response.content_length} bytes]")
    
    return response

class ClinicalTrialsPPTGenerator:
    def __init__(self, json_data, slide_bg_url="", master_bg_url=""):
        """
        Initialize the PowerPoint generator
        
        Args:
            json_data: Dictionary containing the clinical trials data
            slide_bg_url: URL for slide background image
            master_bg_url: URL for master slide background image
        """
        if not json_data:
            logger.warning("Empty JSON data provided")
            json_data = {}
        
        self.data = json_data.get('organizedClinicalTrials', {})
        
        if not self.data:
            logger.warning("No organizedClinicalTrials found in JSON data")
            logger.info(f"Available keys: {list(json_data.keys())}")
            if 'summary' in json_data or 'sponsors' in json_data:
                logger.info("Using root-level data structure")
                self.data = json_data
        
        self.raw_data = json_data
        self.slide_bg_url = slide_bg_url
        self.master_bg_url = master_bg_url
        self.prs = Presentation()
        self.prs.slide_width = Inches(10)
        self.prs.slide_height = Inches(7.5)
        
        # Define content area with margins
        self.top_margin = Inches(0.5)
        self.bottom_margin = Inches(0.5)
        self.left_margin = Inches(0.5)
        self.right_margin = Inches(0.5)
        self.content_width = self.prs.slide_width - self.left_margin - self.right_margin
        self.content_height = self.prs.slide_height - self.top_margin - self.bottom_margin
        
        # Font sizes - CONSISTENT ACROSS ALL PAGES
        self.heading_font_size = 18
        self.subheading_font_size = 14
        self.paragraph_font_size = 11
        
        # Create temporary directory for images
        self.temp_dir = tempfile.mkdtemp()
        
        # Colors
        self.orange_color = RGBColor(213, 126, 0)
        self.light_yellow_color = RGBColor(255, 229, 153)
        self.blue_color = RGBColor(0, 112, 192)
        self.dark_blue_color = RGBColor(0, 70, 135)
        self.black_color = RGBColor(0, 0, 0)
        self.gray_color = RGBColor(128, 128, 128)
        self.light_gray_color = RGBColor(242, 242, 242)
        
        # Phase colors - MORE DISTINCT
        self.phase_colors = [
            RGBColor(52, 152, 219),   # Bright Blue - Phase 1
            RGBColor(46, 204, 113),   # Green - Phase 2
            RGBColor(241, 196, 15),   # Yellow/Gold - Phase 3
            RGBColor(231, 76, 60),    # Red - Phase 4
            RGBColor(155, 89, 182),   # Purple - Other phases
            RGBColor(26, 188, 156),   # Teal
            RGBColor(230, 126, 34)    # Orange
        ]
        
        logger.info(f"Generator initialized with {len(self.data.get('sponsors', []))} sponsors")
    
    def download_image(self, url, filename):
        """Download image from URL and save locally"""
        if not url or not url.strip():
            logger.info("No image URL provided, skipping")
            return None
            
        try:
            logger.info(f"Attempting to download image from: {url}")
            
            max_retries = 2
            for attempt in range(max_retries):
                try:
                    response = requests.get(
                        url, 
                        timeout=60,
                        headers={
                            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
                            'Accept': 'image/*,*/*;q=0.8',
                            'Accept-Encoding': 'gzip, deflate'
                        },
                        allow_redirects=True,
                        stream=True
                    )
                    
                    if response.status_code == 200:
                        content_type = response.headers.get('content-type', '')
                        if not content_type.startswith('image/'):
                            logger.warning(f"URL does not return image content: {content_type}")
                            return None
                        
                        content_length = response.headers.get('content-length')
                        if content_length and int(content_length) > 20 * 1024 * 1024:
                            logger.warning(f"Image too large ({content_length} bytes), skipping")
                            return None
                        
                        filepath = os.path.join(self.temp_dir, filename)
                        with open(filepath, 'wb') as f:
                            for chunk in response.iter_content(chunk_size=8192):
                                f.write(chunk)
                        
                        if os.path.exists(filepath) and os.path.getsize(filepath) > 0:
                            logger.info(f"Image downloaded successfully: {filepath}")
                            return filepath
                        else:
                            logger.warning(f"Downloaded file is empty or doesn't exist")
                            return None
                            
                    elif response.status_code == 404:
                        logger.warning(f"Image not found (404): {url} - Skipping")
                        return None
                    elif response.status_code in [403, 401]:
                        logger.warning(f"Access denied ({response.status_code}): {url} - Skipping")
                        return None
                    else:
                        logger.warning(f"HTTP {response.status_code} for {url}")
                        if attempt < max_retries - 1:
                            logger.info(f"Retrying download (attempt {attempt + 2}/{max_retries})")
                            time.sleep(2)
                            continue
                        return None
                        
                except requests.exceptions.Timeout:
                    logger.warning(f"Timeout downloading image (attempt {attempt + 1}/{max_retries})")
                    if attempt < max_retries - 1:
                        continue
                    return None
                except requests.exceptions.ConnectionError:
                    logger.warning(f"Connection error (attempt {attempt + 1}/{max_retries})")
                    if attempt < max_retries - 1:
                        time.sleep(1)
                        continue
                    return None
                break
                
        except Exception as e:
            logger.warning(f"Unexpected error downloading image: {e}")
            return None
    
    def add_background_image(self, slide, image_path):
        """Add background image to slide"""
        if image_path and os.path.exists(image_path):
            try:
                slide_width = self.prs.slide_width
                slide_height = self.prs.slide_height
                
                pic = slide.shapes.add_picture(image_path, 0, 0, slide_width, slide_height)
                slide.shapes._spTree.remove(pic._element)
                slide.shapes._spTree.insert(2, pic._element)
                logger.info(f"Background image added: {image_path}")
            except Exception as e:
                logger.error(f"Error adding background image: {e}")
    
    def split_text_into_chunks(self, text, max_chars_per_slide):
        """Split text into chunks that fit on slides - IMPROVED"""
        if not text:
            return [""]
        
        # Split by paragraphs first
        paragraphs = text.split('\n\n')
        chunks = []
        current_chunk = ""
        
        for para in paragraphs:
            para = para.strip()
            if not para:
                continue
            
            # If adding this paragraph exceeds limit
            if len(current_chunk) + len(para) + 2 > max_chars_per_slide:
                if current_chunk:
                    chunks.append(current_chunk.strip())
                    current_chunk = para
                else:
                    # Single paragraph is too long, split by sentences
                    sentences = para.split('. ')
                    for sentence in sentences:
                        if len(current_chunk) + len(sentence) + 2 > max_chars_per_slide:
                            if current_chunk:
                                chunks.append(current_chunk.strip())
                            current_chunk = sentence
                        else:
                            current_chunk += (". " if current_chunk else "") + sentence
            else:
                current_chunk += ("\n\n" if current_chunk else "") + para
        
        if current_chunk:
            chunks.append(current_chunk.strip())
        
        return chunks if chunks else [""]
    
    def format_text_safely(self, text_frame, text, font_size, bold=False, color=None, alignment=PP_ALIGN.LEFT):
        """Safely format text with null checks"""
        if not text:
            text = ""
        text_frame.text = str(text)
        
        if text_frame.paragraphs:
            para = text_frame.paragraphs[0]
            para.alignment = alignment
            para.line_spacing = 1.2
            if para.runs:
                run = para.runs[0]
                run.font.size = Pt(font_size)
                run.font.bold = bold
                if color:
                    run.font.color.rgb = color
                return run
        return None
    
    def create_title_slide(self):
        """Create the title slide"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        slide_bg_path = None
        if self.slide_bg_url:
            slide_bg_path = self.download_image(self.slide_bg_url, "slide_bg.jpg")
            if slide_bg_path:
                self.add_background_image(slide, slide_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(2))
        title_frame = title_box.text_frame
        title_frame.text = "MedSphere Navigator"
        title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        if title_frame.paragraphs:
            title_para = title_frame.paragraphs[0]
            title_para.alignment = PP_ALIGN.CENTER
            if title_para.runs:
                title_run = title_para.runs[0]
                title_run.font.size = Pt(44)
                title_run.font.bold = True
                title_run.font.color.rgb = RGBColor(224, 107, 32)
        
        # Add subtitle
        subtitle_para = title_frame.add_paragraph()
        subtitle_para.text = "Clinical Trials Intelligence Report"
        subtitle_para.alignment = PP_ALIGN.CENTER
        subtitle_para.space_before = Pt(12)
        if subtitle_para.runs:
            subtitle_run = subtitle_para.runs[0]
            subtitle_run.font.size = Pt(24)
            subtitle_run.font.color.rgb = RGBColor(224, 107, 32)
        
        # Add date
        date_box = slide.shapes.add_textbox(Inches(1), Inches(5.5), Inches(8), Inches(0.6))
        date_frame = date_box.text_frame
        date_para = date_frame.paragraphs[0]
        date_para.text = datetime.now().strftime("%B %d, %Y • %H:%M")
        date_para.alignment = PP_ALIGN.CENTER
        if date_para.runs:
            date_run = date_para.runs[0]
            date_run.font.size = Pt(18)
            date_run.font.color.rgb = self.gray_color
        
        return slide
    
    def create_summary_slide(self):
        """Create summary slide with statistics boxes"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        master_bg_path = None
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, 
            f"Market Insights Report Created on {datetime.now().strftime('%m/%d/%Y %H:%M')}", 
            self.heading_font_size, 
            bold=True, 
            color=self.dark_blue_color, 
            alignment=PP_ALIGN.CENTER
        )
        
        # Get summary data
        summary = self.data.get('summary', {})
        scope_text = summary.get('scopetitle', 'Clinical trials analysis') or 'Clinical trials analysis'
        
        # Add scope
        scope_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin + Inches(0.8), 
            self.content_width, 
            Inches(0.8)
        )
        scope_frame = scope_box.text_frame
        scope_frame.word_wrap = True
        self.format_text_safely(
            scope_frame, 
            f"Scope: {scope_text}", 
            self.subheading_font_size, 
            color=self.gray_color, 
            alignment=PP_ALIGN.CENTER
        )
        
        # Create summary boxes
        box_data = [
            {'count': summary.get('unique_sponsor_count', 0) or 0, 'label': 'Companies'},
            {'count': summary.get('unique_brand_count', 0) or 0, 'label': 'Brands'},
            {'count': summary.get('total_clinical_trials', 0) or 0, 'label': 'Trials'},
            {'count': summary.get('total_news_count', 0) or 0, 'label': 'News'},
            {'count': summary.get('total_earnings_calls', 0) or 0, 'label': 'Earning Calls'}
        ]
        
        box_width = Inches(2.6)
        box_height = Inches(1.3)
        start_x = self.left_margin + Inches(0.3)
        start_y = self.top_margin + Inches(2.2)
        padding_x = Inches(0.4)
        padding_y = Inches(0.4)
        
        for i, box_info in enumerate(box_data):
            row = i // 3
            col = i % 3
            
            x = start_x + col * (box_width + padding_x)
            y = start_y + row * (box_height + padding_y)
            
            box_shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, box_width, box_height)
            box_shape.fill.solid()
            box_shape.fill.fore_color.rgb = self.orange_color
            box_shape.line.width = Pt(2)
            box_shape.line.color.rgb = self.orange_color
            box_shape.shadow.inherit = False
            
            text_frame = box_shape.text_frame
            text_frame.clear()
            text_frame.margin_left = Inches(0.1)
            text_frame.margin_right = Inches(0.1)
            text_frame.margin_top = Inches(0.15)
            text_frame.margin_bottom = Inches(0.1)
            
            count_para = text_frame.paragraphs[0]
            count_para.text = str(box_info['count'])
            count_para.alignment = PP_ALIGN.CENTER
            count_para.space_after = Pt(2)
            if count_para.runs:
                count_run = count_para.runs[0]
                count_run.font.size = Pt(32)
                count_run.font.bold = True
                count_run.font.color.rgb = RGBColor(255, 255, 255)
            
            label_para = text_frame.add_paragraph()
            label_para.text = f"{box_info['label']}"
            label_para.alignment = PP_ALIGN.CENTER
            if label_para.runs:
                label_run = label_para.runs[0]
                label_run.font.size = Pt(13)
                label_run.font.bold = True
                label_run.font.color.rgb = self.light_yellow_color
            
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        return slide
    
    def create_main_executive_summary_slide(self):
        """Create main executive summary with proper pagination - FIXED"""
        slide_layout = self.prs.slide_layouts[6]
        
        summary = self.data.get('summary', {})
        main_executive = summary.get('mainexecutive', 'Executive summary is being processed.')
        
        if not main_executive:
            main_executive = 'Executive summary is being processed.'
        
        # Calculate max characters per slide (considering margins and font)
        max_chars = 1800  # Conservative estimate for readable text
        
        # Split text into chunks
        chunks = self.split_text_into_chunks(main_executive, max_chars)
        
        for page_num, chunk in enumerate(chunks, 1):
            slide = self.prs.slides.add_slide(slide_layout)
            
            # Add background
            if self.master_bg_url:
                master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
            
            # Add title - CONSISTENT HEADING SIZE
            title_text = "Executive Summary"
            if len(chunks) > 1:
                title_text += f" (Page {page_num} of {len(chunks)})"
            
            title_box = slide.shapes.add_textbox(
                self.left_margin, 
                self.top_margin, 
                self.content_width, 
                Inches(0.6)
            )
            title_frame = title_box.text_frame
            self.format_text_safely(
                title_frame, 
                title_text, 
                self.heading_font_size,  # CONSISTENT
                bold=True, 
                color=self.dark_blue_color, 
                alignment=PP_ALIGN.CENTER
            )
            
            # Add content - CONSISTENT PARAGRAPH SIZE
            content_box = slide.shapes.add_textbox(
                self.left_margin, 
                self.top_margin + Inches(0.8), 
                self.content_width, 
                self.content_height - Inches(0.8)
            )
            content_frame = content_box.text_frame
            content_frame.word_wrap = True
            content_frame.text = chunk
            
            for para in content_frame.paragraphs:
                para.alignment = PP_ALIGN.LEFT
                para.line_spacing = 1.2
                para.space_after = Pt(8)
                for run in para.runs:
                    run.font.size = Pt(self.paragraph_font_size)  # CONSISTENT
                    run.font.color.rgb = self.black_color
    
    def create_phase_distribution_chart(self):
        """Create phase distribution chart - FIXED WIDTH & COLORS"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            "Clinical Trials by Phase Distribution",
            self.heading_font_size,
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.CENTER
        )
        
        # Count phases
        phase_counts = {}
        sponsors = self.data.get('sponsors', [])
        for sponsor in sponsors:
            trials = sponsor.get('clinical_trials', [])
            for trial in trials:
                phase = trial.get('phase', 'Unknown') or 'Unknown'
                phase = phase.replace('PHASE', 'Phase ').strip()
                phase_counts[phase] = phase_counts.get(phase, 0) + 1
        
        if not phase_counts:
            no_data_box = slide.shapes.add_textbox(
                Inches(2), Inches(3), Inches(6), Inches(1)
            )
            no_data_frame = no_data_box.text_frame
            self.format_text_safely(
                no_data_frame,
                "No phase data available",
                16,
                color=self.gray_color,
                alignment=PP_ALIGN.CENTER
            )
            return slide
        
        # Sort phases
        phase_order = ['Phase 1', 'Phase 2', 'Phase 3', 'Phase 4']
        sorted_phases = []
        for phase in phase_order:
            if phase in phase_counts:
                sorted_phases.append((phase, phase_counts[phase]))
        for phase, count in phase_counts.items():
            if phase not in phase_order:
                sorted_phases.append((phase, count))
        
        # Chart dimensions - FIXED: 50% width
        chart_start_y = self.top_margin + Inches(1.2)
        chart_height = self.content_height - Inches(1.5)
        chart_width = self.content_width * 0.5  # 50% WIDTH
        chart_start_x = self.left_margin + (self.content_width - chart_width) / 2  # Center it
        
        max_count = max([count for _, count in sorted_phases])
        bar_width = (chart_width / len(sorted_phases)) * 0.7
        spacing = (chart_width / len(sorted_phases)) * 0.3
        
        for idx, (phase, count) in enumerate(sorted_phases):
            bar_height = (count / max_count) * chart_height * 0.7
            
            x = chart_start_x + idx * (bar_width + spacing)
            y = chart_start_y + chart_height - bar_height - Inches(0.8)
            
            # Create bar with DISTINCT COLOR
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, bar_width, bar_height)
            bar.fill.solid()
            bar.fill.fore_color.rgb = self.phase_colors[idx % len(self.phase_colors)]
            bar.line.color.rgb = self.phase_colors[idx % len(self.phase_colors)]
            
            # Add count
            count_box = slide.shapes.add_textbox(x, y - Inches(0.3), bar_width, Inches(0.3))
            count_frame = count_box.text_frame
            self.format_text_safely(
                count_frame,
                str(count),
                14,
                bold=True,
                color=self.black_color,
                alignment=PP_ALIGN.CENTER
            )
            
            # Add phase label
            label_box = slide.shapes.add_textbox(
                x, 
                chart_start_y + chart_height - Inches(0.5), 
                bar_width, 
                Inches(0.4)
            )
            label_frame = label_box.text_frame
            label_frame.word_wrap = True
            self.format_text_safely(
                label_frame,
                phase,
                11,
                bold=True,
                color=self.dark_blue_color,
                alignment=PP_ALIGN.CENTER
            )
        
        # Add total
        total = sum([count for _, count in sorted_phases])
        total_box = slide.shapes.add_textbox(
            self.left_margin,
            self.prs.slide_height - self.bottom_margin - Inches(0.5),
            self.content_width,
            Inches(0.4)
        )
        total_frame = total_box.text_frame
        self.format_text_safely(
            total_frame,
            f"Total Clinical Trials: {total}",
            12,
            bold=True,
            color=self.gray_color,
            alignment=PP_ALIGN.CENTER
        )
        
        return slide
    
    def create_clinical_trials_table(self):
        """Create slides with clinical trials data in table format"""
        slides = []
        sponsors = self.data.get('sponsors', [])
        
        if not sponsors:
            logger.info("No sponsors found")
            return slides
        
        all_trials = []
        for sponsor in sponsors:
            trials = sponsor.get('clinical_trials', [])
            if trials:
                for trial in trials:
                    all_trials.append(trial)
        
        if not all_trials:
            logger.info("No clinical trials found")
            return slides
        
        max_rows_per_slide = 4
        trials_processed = 0
        
        while trials_processed < len(all_trials):
            slide_layout = self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(slide_layout)
            slides.append(slide)
            
            # Add background
            if self.master_bg_url:
                master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(1.5), Inches(0.2), Inches(7), Inches(0.6))
            title_frame = title_box.text_frame
            self.format_text_safely(
                title_frame, 
                "Product/Compounds Overview", 
                self.heading_font_size, 
                bold=True, 
                color=self.black_color, 
                alignment=PP_ALIGN.CENTER
            )
            
            # Create table
            rows = min(max_rows_per_slide + 1, len(all_trials) - trials_processed + 1)
            cols = 7
            table = slide.shapes.add_table(rows, cols, Inches(0.2), Inches(1), Inches(9.6), Inches(5.5)).table
            
            col_widths = [Inches(1.2), Inches(1.5), Inches(2), Inches(0.8), Inches(1.2), Inches(1.2), Inches(1.7)]
            for i, width in enumerate(col_widths):
                table.columns[i].width = width
            
            # Header row
            headers = ['Company', 'Product', 'Indication', 'Phase', 'Trial Start', 'Trial End', 'Expected Approval']
            header_row = table.rows[0]
            for i, header in enumerate(headers):
                cell = header_row.cells[i]
                cell.text = header
                cell.fill.solid()
                cell.fill.fore_color.rgb = self.blue_color
                
                if cell.text_frame.paragraphs:
                    paragraph = cell.text_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.bold = True
                        run.font.size = Pt(12)
                        run.font.color.rgb = RGBColor(255, 255, 255)
            
            # Data rows
            current_trials = all_trials[trials_processed:trials_processed + max_rows_per_slide]
            for row_idx, trial in enumerate(current_trials, 1):
                if row_idx >= rows:
                    break
                    
                row = table.rows[row_idx]
                fill_color = RGBColor(211, 211, 211) if row_idx % 2 == 0 else RGBColor(255, 255, 255)
                
                row_data = [
                    trial.get('sponsor', ''),
                    trial.get('primary_brand', ''),
                    trial.get('indication', ''),
                    trial.get('phase', ''),
                    trial.get('startdate', ''),
                    trial.get('enddate', ''),
                    trial.get('expected_approval', '')
                ]
                
                for col_idx, data in enumerate(row_data):
                    cell = row.cells[col_idx]
                    cell.text = str(data)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = fill_color
                    
                    paragraph = cell.text_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    run = paragraph.runs[0]
                    run.font.size = Pt(10)
                    run.font.color.rgb = self.black_color
                    
                    if col_idx == 1 and trial.get('url'):
                        try:
                            run.hyperlink.address = trial['url']
                        except:
                            pass
            
            trials_processed += max_rows_per_slide
        
        return slides
    
    def create_events_slide(self):
        """Create slide for upcoming events"""
        summary = self.data.get('summary', {})
        global_events = summary.get('globaleventArray', [])
        
        if not global_events:
            logger.info("No global events found")
            return None
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        scope_title = summary.get('scopetitle', 'events')
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            f"Upcoming Events and Conferences",
            self.heading_font_size,
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.CENTER
        )
        
        subtitle_box = slide.shapes.add_textbox(
            self.left_margin,
            self.top_margin + Inches(0.7),
            self.content_width,
            Inches(0.4)
        )
        subtitle_frame = subtitle_box.text_frame
        self.format_text_safely(
            subtitle_frame,
            f"Related to: {scope_title}",
            self.subheading_font_size,
            color=self.gray_color,
            alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(1.3)
        event_height = Inches(0.35)
        max_y = self.prs.slide_height - self.bottom_margin - Inches(0.5)
        
        for idx, event in enumerate(global_events[:15], 1):
            event_title = event.get('title', 'Event') or 'Event'
            event_url = event.get('url', '')
            
            if y_offset + event_height > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                if self.master_bg_url:
                    master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                    if master_bg_path:
                        self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin,
                    self.top_margin,
                    self.content_width,
                    Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame,
                    f"Upcoming Events and Conferences (continued)",
                    self.heading_font_size,
                    bold=True,
                    color=self.dark_blue_color,
                    alignment=PP_ALIGN.CENTER
                )
                
                y_offset = self.top_margin + Inches(1.0)
            
            event_box = slide.shapes.add_textbox(
                self.left_margin + Inches(0.2),
                y_offset,
                self.content_width - Inches(0.4),
                event_height
            )
            event_frame = event_box.text_frame
            event_frame.word_wrap = True
            run = self.format_text_safely(
                event_frame,
                f"{idx}. {event_title}",
                self.paragraph_font_size,
                color=self.black_color,
                alignment=PP_ALIGN.LEFT
            )
            
            if run and event_url:
                try:
                    run.hyperlink.address = event_url
                    run.font.color.rgb = self.blue_color
                    run.font.underline = True
                except:
                    pass
            
            y_offset += event_height + Inches(0.05)
        
        return slide
    
    def create_sponsor_slides(self):
        """Create detailed slides for each sponsor"""
        slides = []
        sponsors = self.data.get('sponsors', [])
        
        for sponsor in sponsors:
            sponsor_slides = self.create_sponsor_overview_slide(sponsor)
            
            if isinstance(sponsor_slides, list):
                slides.extend(sponsor_slides)
            else:
                slides.append(sponsor_slides)
            
            clinical_trials = sponsor.get('clinical_trials', [])
            for trial in clinical_trials:
                brand_slide = self.create_brand_detail_slide(trial)
                slides.append(brand_slide)
                
                brand_news = trial.get('brand_news', [])
                if brand_news:
                    news_slides = self.create_brand_news_slides(trial.get('primary_brand', 'Brand'), brand_news)
                    slides.extend(news_slides)
            
            earnings_calls = sponsor.get('earnings_calls_summary', [])
            if earnings_calls:
                earnings_slides = self.create_earnings_slides(earnings_calls)
                slides.extend(earnings_slides)
        
        return slides
    
    def create_sponsor_overview_slide(self, sponsor):
        """Create overview slide for sponsor - FIXED OVERLAPPING"""
        slides = []
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        slides.append(slide)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        sponsor_name = sponsor.get('sponsor_name', 'Unknown Sponsor')
        
        # Add logo if available
        logo_height = Inches(0)
        logo_url = sponsor.get('logoUrl', '')
        if logo_url:
            try:
                logo_filename = f"logo_{str(uuid.uuid4())[:8]}.png"
                logo_path = self.download_image(logo_url, logo_filename)
                if logo_path:
                    logo_pic = slide.shapes.add_picture(
                        logo_path, 
                        self.left_margin, 
                        self.top_margin, 
                        Inches(1.5), 
                        Inches(1.5)
                    )
                    logo_height = Inches(1.5)
            except Exception as e:
                logger.error(f"Error adding logo: {e}")
        
        # Add sponsor name
        name_start = self.left_margin + (Inches(1.8) if logo_height > 0 else 0)
        name_box = slide.shapes.add_textbox(
            name_start, 
            self.top_margin, 
            self.content_width - (Inches(1.8) if logo_height > 0 else 0), 
            Inches(0.8)
        )
        name_frame = name_box.text_frame
        self.format_text_safely(
            name_frame, 
            sponsor_name, 
            self.heading_font_size, 
            bold=True, 
            color=self.dark_blue_color, 
            alignment=PP_ALIGN.LEFT
        )
        
        # FIXED: Start from proper position
        current_y = self.top_margin + max(logo_height, Inches(0.8)) + Inches(0.2)
        
        # Add website
        url = sponsor.get('url', '')
        if url:
            website_box = slide.shapes.add_textbox(
                self.left_margin, 
                current_y, 
                self.content_width, 
                Inches(0.4)
            )
            website_frame = website_box.text_frame
            run = self.format_text_safely(
                website_frame, 
                f"Website: {url}", 
                self.paragraph_font_size, 
                bold=True, 
                color=self.blue_color, 
                alignment=PP_ALIGN.LEFT
            )
            if run:
                try:
                    run.hyperlink.address = url
                    run.font.underline = True
                except:
                    pass
            current_y += Inches(0.5)
        
        # FIXED: Calculate available space for "about" section BEFORE clinical events
        clinical_events = sponsor.get('clinicalevent', [])
        
        # Reserve space for clinical events at bottom if they exist
        reserved_for_events = Inches(0)
        if clinical_events:
            # Title + 5 events max
            reserved_for_events = Inches(0.5) + min(len(clinical_events), 5) * Inches(0.3) + Inches(0.3)
        
        # Calculate available space for about text
        available_height = self.prs.slide_height - self.bottom_margin - current_y - reserved_for_events
        
        # Add about information with proper pagination
        about = sponsor.get('about', '')
        if about:
            # Calculate if text fits
            max_chars_for_space = int(available_height / Inches(0.15) * 80)  # Rough estimate
            
            if len(about) > max_chars_for_space:
                # Split into chunks
                chunks = self.split_text_into_chunks(about, max_chars_for_space)
                
                # Add first chunk to current slide
                about_box = slide.shapes.add_textbox(
                    self.left_margin, 
                    current_y, 
                    self.content_width, 
                    available_height - Inches(0.2)
                )
                about_frame = about_box.text_frame
                about_frame.word_wrap = True
                self.format_text_safely(
                    about_frame, 
                    chunks[0], 
                    self.paragraph_font_size, 
                    color=self.black_color, 
                    alignment=PP_ALIGN.LEFT
                )
                
                # Create continuation slides for remaining chunks
                for chunk in chunks[1:]:
                    cont_slide = self.prs.slides.add_slide(slide_layout)
                    slides.append(cont_slide)
                    if self.master_bg_url:
                        master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                        if master_bg_path:
                            self.add_background_image(cont_slide, master_bg_path)
                    
                    title_box = cont_slide.shapes.add_textbox(
                        self.left_margin,
                        self.top_margin,
                        self.content_width,
                        Inches(0.6)
                    )
                    title_frame = title_box.text_frame
                    self.format_text_safely(
                        title_frame,
                        f"{sponsor_name} (continued)",
                        self.heading_font_size,
                        bold=True,
                        color=self.dark_blue_color,
                        alignment=PP_ALIGN.CENTER
                    )
                    
                    cont_about_box = cont_slide.shapes.add_textbox(
                        self.left_margin,
                        self.top_margin + Inches(0.8),
                        self.content_width,
                        self.content_height - Inches(0.8)
                    )
                    cont_about_frame = cont_about_box.text_frame
                    cont_about_frame.word_wrap = True
                    self.format_text_safely(
                        cont_about_frame,
                        chunk,
                        self.paragraph_font_size,
                        color=self.black_color,
                        alignment=PP_ALIGN.LEFT
                    )
            else:
                # Fits on current slide
                about_box = slide.shapes.add_textbox(
                    self.left_margin, 
                    current_y, 
                    self.content_width, 
                    available_height - Inches(0.2)
                )
                about_frame = about_box.text_frame
                about_frame.word_wrap = True
                self.format_text_safely(
                    about_frame, 
                    about, 
                    self.paragraph_font_size, 
                    color=self.black_color, 
                    alignment=PP_ALIGN.LEFT
                )
        
        # FIXED: Add clinical events at BOTTOM of first slide (not overlapping)
        if clinical_events:
            last_slide = slides[0]  # Always add to first slide at bottom
            
            # Calculate position from bottom
            events_start_y = self.prs.slide_height - self.bottom_margin - reserved_for_events
            
            events_title_box = last_slide.shapes.add_textbox(
                self.left_margin, 
                events_start_y, 
                self.content_width, 
                Inches(0.4)
            )
            events_title_frame = events_title_box.text_frame
            self.format_text_safely(
                events_title_frame,
                "Clinical Events",
                self.subheading_font_size,
                bold=True,
                color=self.dark_blue_color,
                alignment=PP_ALIGN.LEFT
            )
            
            current_y = events_start_y + Inches(0.5)
            for event in clinical_events[:5]:
                event_title = event.get('title', 'Event') or 'Event'
                event_url = event.get('url', '')
                
                event_box = last_slide.shapes.add_textbox(
                    self.left_margin + Inches(0.2), 
                    current_y, 
                    self.content_width - Inches(0.2), 
                    Inches(0.3)
                )
                event_frame = event_box.text_frame
                event_frame.word_wrap = True
                run = self.format_text_safely(
                    event_frame,
                    f"• {event_title}",
                    10,
                    color=self.black_color,
                    alignment=PP_ALIGN.LEFT
                )
                
                if run and event_url:
                    try:
                        run.hyperlink.address = event_url
                        run.font.color.rgb = self.blue_color
                        run.font.underline = True
                    except:
                        pass
                
                current_y += Inches(0.3)
        
        return slides[0] if len(slides) == 1 else slides
    
    def create_brand_detail_slide(self, trial):
        """Create detailed slide for a brand/compound - FIXED OVERLAPPING & CONSISTENT FONTS"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # CONSISTENT: Title
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            "Compound Details",
            self.heading_font_size,  # CONSISTENT
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.LEFT
        )
        
        current_y = self.top_margin + Inches(0.7)
        
        # Brand information
        brand_info = trial.get('aboutbrand', {})
        brand_name = brand_info.get('name', trial.get('primary_brand', 'Unknown'))
        brand_about = brand_info.get('about', '')
        trial_title = trial.get('title', '')
        
        # Calculate space for brand section
        brand_text = brand_name
        if trial_title:
            brand_text += f"\n{trial_title}"
        if brand_about:
            brand_text += f"\n\n{brand_about}"
        
        # FIXED: Calculate proper height and don't overlap with clinical details
        # Reserve space for clinical details section (title + table)
        reserved_for_clinical = Inches(3.2)  # Table + title + margins
        available_for_brand = self.prs.slide_height - self.bottom_margin - current_y - reserved_for_clinical
        
        brand_box = slide.shapes.add_textbox(
            self.left_margin, 
            current_y, 
            self.content_width, 
            available_for_brand
        )
        brand_frame = brand_box.text_frame
        brand_frame.word_wrap = True
        brand_frame.text = brand_text
        
        # CONSISTENT: Format brand text
        for para in brand_frame.paragraphs:
            para.alignment = PP_ALIGN.LEFT
            para.line_spacing = 1.2
            for run in para.runs:
                run.font.size = Pt(self.paragraph_font_size)  # CONSISTENT
                run.font.color.rgb = self.black_color
        
        # FIXED: Clinical details start AFTER brand section
        clinical_start_y = current_y + available_for_brand + Inches(0.2)
        
        # CONSISTENT: Clinical details title
        clinical_title_box = slide.shapes.add_textbox(
            self.left_margin, 
            clinical_start_y, 
            self.content_width, 
            Inches(0.5)
        )
        clinical_title_frame = clinical_title_box.text_frame
        self.format_text_safely(
            clinical_title_frame,
            "Clinical Details",
            self.heading_font_size,  # CONSISTENT
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.LEFT
        )
        
        # Create clinical details table
        table_y = clinical_start_y + Inches(0.6)
        table = slide.shapes.add_table(
            2, 10, 
            Inches(0.2), 
            table_y, 
            Inches(9.6), 
            Inches(2)
        ).table
        
        # Set column widths
        col_widths = [Inches(0.9)] * 10
        for i, width in enumerate(col_widths):
            table.columns[i].width = width
        
        # Header row
        headers = ['Compound', 'Trial No', 'MOA', 'Phase', 'Launch Assumption', 
                  'Indication', 'Trial Details', 'Start Date', 'End Date', 'Location']
        
        header_row = table.rows[0]
        for i, header in enumerate(headers):
            cell = header_row.cells[i]
            cell.text = header
            cell.fill.solid()
            cell.fill.fore_color.rgb = self.blue_color
            
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.CENTER
            run = paragraph.runs[0]
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(255, 255, 255)
        
        # FIXED: Data row - only include N values if they exist
        nct_parts = []
        target_n = trial.get('targetN', '')
        current_n = trial.get('currentN', '')
        status = trial.get('status', '')
        
        if target_n:
            nct_parts.append(f"Target N: {target_n}")
        if current_n:
            nct_parts.append(f"Current N: {current_n}")
        if status:
            nct_parts.append(f"Status: {status}")
        
        nct_text = "\n".join(nct_parts) if nct_parts else "N/A"
        
        row_data = [
            trial.get('primary_brand', ''),
            trial.get('nct_id', ''),
            brand_info.get('moa', ''),
            trial.get('phase', ''),
            brand_info.get('launchassumption', ''),
            trial.get('indication', ''),
            nct_text,
            trial.get('startdate', ''),
            trial.get('enddate', ''),
            trial.get('location', '')
        ]
        
        data_row = table.rows[1]
        for i, data in enumerate(row_data):
            cell = data_row.cells[i]
            cell.text = str(data) if data else ''
            
            # CONSISTENT: Same font size
            paragraph = cell.text_frame.paragraphs[0]
            paragraph.alignment = PP_ALIGN.CENTER
            run = paragraph.runs[0]
            run.font.size = Pt(8)  # CONSISTENT
            run.font.color.rgb = self.black_color
            
            if i == 1 and trial.get('url'):
                try:
                    run.hyperlink.address = trial['url']
                    run.font.color.rgb = self.blue_color
                except:
                    pass
        
        return slide
    
    def create_brand_news_slides(self, brand_name, brand_news):
        """Create slides for brand news"""
        slides = []
        
        if not brand_news:
            return slides
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        slides.append(slide)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            f"News for {brand_name}",
            self.heading_font_size,
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin
        
        for news in brand_news:
            news_title = news.get('title', 'No title') or 'No title'
            news_url = news.get('url', '')
            news_source = news.get('source', 'Unknown Source') or 'Unknown Source'
            news_datetime = news.get('dateTime', 'Unknown Date') or 'Unknown Date'
            news_summary = news.get('summary', 'No summary available') or 'No summary available'
            
            # Estimate space needed
            title_height = Inches(0.4)
            date_height = Inches(0.3)
            summary_lines = len(news_summary) // 100 + 1
            summary_height = Inches(0.15 * summary_lines)
            total_needed = title_height + date_height + summary_height + Inches(0.3)
            
            # Check if new slide needed
            if y_offset + total_needed > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                slides.append(slide)
                if self.master_bg_url:
                    master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                    if master_bg_path:
                        self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin,
                    self.top_margin,
                    self.content_width,
                    Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame,
                    f"News for {brand_name} (continued)",
                    self.heading_font_size,
                    bold=True,
                    color=self.dark_blue_color,
                    alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Add news title
            title_box = slide.shapes.add_textbox(
                self.left_margin, 
                y_offset, 
                self.content_width, 
                title_height
            )
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            run = self.format_text_safely(
                title_frame,
                news_title,
                self.subheading_font_size,
                bold=True,
                color=self.black_color,
                alignment=PP_ALIGN.LEFT
            )
            
            if run and news_url:
                try:
                    run.hyperlink.address = news_url
                    run.font.color.rgb = self.blue_color
                    run.font.underline = True
                except:
                    pass
            
            y_offset += title_height + Inches(0.05)
            
            # Add date and source
            date_box = slide.shapes.add_textbox(
                self.left_margin, 
                y_offset, 
                self.content_width, 
                date_height
            )
            date_frame = date_box.text_frame
            self.format_text_safely(
                date_frame,
                f"{news_datetime} | {news_source}",
                9,
                color=self.gray_color,
                alignment=PP_ALIGN.LEFT
            )
            
            y_offset += date_height + Inches(0.05)
            
            # Add summary
            summary_box = slide.shapes.add_textbox(
                self.left_margin, 
                y_offset, 
                self.content_width, 
                summary_height
            )
            summary_frame = summary_box.text_frame
            summary_frame.word_wrap = True
            self.format_text_safely(
                summary_frame,
                news_summary,
                self.paragraph_font_size,
                color=self.black_color,
                alignment=PP_ALIGN.LEFT
            )
            
            y_offset += summary_height + Inches(0.3)
        
        return slides
    
    def create_earnings_slides(self, earnings_calls):
        """Create slides for earnings calls"""
        slides = []
        
        if not earnings_calls:
            return slides
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        slides.append(slide)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(
            self.left_margin,
            self.top_margin,
            self.content_width,
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            "Earnings Calls Summary",
            self.heading_font_size,
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin
        
        for call in earnings_calls:
            title = call.get('title', 'Earnings Call') or 'Earnings Call'
            summary = call.get('summary', 'No summary available') or 'No summary available'
            
            # Estimate heights
            title_height = Inches(0.4)
            summary_lines = len(summary) // 100 + 1
            summary_height = Inches(0.15 * summary_lines)
            total_needed = title_height + summary_height + Inches(0.3)
            
            # Check if new slide needed
            if y_offset + total_needed > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                slides.append(slide)
                if self.master_bg_url:
                    master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                    if master_bg_path:
                        self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin,
                    self.top_margin,
                    self.content_width,
                    Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame,
                    "Earnings Calls Summary (continued)",
                    self.heading_font_size,
                    bold=True,
                    color=self.dark_blue_color,
                    alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Add title
            title_box = slide.shapes.add_textbox(
                self.left_margin, 
                y_offset, 
                self.content_width, 
                title_height
            )
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            self.format_text_safely(
                title_frame,
                title,
                self.subheading_font_size,
                bold=True,
                color=self.dark_blue_color,
                alignment=PP_ALIGN.LEFT
            )
            
            y_offset += title_height + Inches(0.1)
            
            # Add summary
            summary_box = slide.shapes.add_textbox(
                self.left_margin, 
                y_offset, 
                self.content_width, 
                summary_height
            )
            summary_frame = summary_box.text_frame
            summary_frame.word_wrap = True
            self.format_text_safely(
                summary_frame,
                summary,
                self.paragraph_font_size,
                color=self.black_color,
                alignment=PP_ALIGN.LEFT
            )
            
            y_offset += summary_height + Inches(0.3)
        
        return slides
    
    def create_prompts_slide(self):
        """Create slide showing prompts - FIXED PAGINATION"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title_box = slide.shapes.add_textbox(
            self.left_margin, 
            self.top_margin, 
            self.content_width, 
            Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame,
            "Prompts Used in Presentation",
            self.heading_font_size,
            bold=True,
            color=self.dark_blue_color,
            alignment=PP_ALIGN.CENTER
        )
        
        summary = self.data.get('summary', {})
        
        prompts = [
            ('News Summary Prompt', summary.get('newsummaryprompt', 'N/A') or 'N/A'),
            ('Earnings Summary Prompt', summary.get('earningsummaryprompt', 'N/A') or 'N/A'),
            ('Sponsor About Prompt', summary.get('sponseraboutprompt', 'N/A') or 'N/A'),
            ('Product About Prompt', summary.get('productaboutprompt', 'N/A') or 'N/A'),
            ('Event About Prompt', summary.get('eventAboutprompt', 'N/A') or 'N/A')
        ]
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin
        
        for prompt_name, prompt_text in prompts:
            # Calculate space needed
            full_text = f"{prompt_name}:\n{prompt_text}"
            text_lines = len(full_text) // 90 + 1
            text_height = Inches(0.15 * text_lines + 0.3)
            
            # Check if new slide needed
            if y_offset + text_height + Inches(0.3) > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                
                # Add background to new slide
                if self.master_bg_url:
                    master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                    if master_bg_path:
                        self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin,
                    self.top_margin,
                    self.content_width,
                    Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame,
                    "Prompts Used in Presentation (continued)",
                    self.heading_font_size,
                    bold=True,
                    color=self.dark_blue_color,
                    alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Add prompt
            prompt_box = slide.shapes.add_textbox(
                self.left_margin,
                y_offset,
                self.content_width,
                text_height
            )
            prompt_frame = prompt_box.text_frame
            prompt_frame.word_wrap = True
            
            # Add prompt name - CONSISTENT SUBHEADING
            prompt_frame.text = f"{prompt_name}:"
            if prompt_frame.paragraphs:
                name_para = prompt_frame.paragraphs[0]
                name_para.alignment = PP_ALIGN.LEFT
                name_para.line_spacing = 1.2
                if name_para.runs:
                    name_run = name_para.runs[0]
                    name_run.font.size = Pt(self.subheading_font_size)  # CONSISTENT
                    name_run.font.bold = True
                    name_run.font.color.rgb = self.dark_blue_color
            
            # Add prompt text - CONSISTENT PARAGRAPH
            text_para = prompt_frame.add_paragraph()
            text_para.text = prompt_text
            text_para.alignment = PP_ALIGN.LEFT
            text_para.space_before = Pt(4)
            text_para.line_spacing = 1.2
            if text_para.runs:
                text_run = text_para.runs[0]
                text_run.font.size = Pt(self.paragraph_font_size)  # CONSISTENT
                text_run.font.color.rgb = self.black_color
            
            y_offset += text_height + Inches(0.3)
        
        return slide
    
    def create_thank_you_slide(self):
        """Create thank you slide"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add thank you text
        thank_you_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(2.5))
        thank_you_frame = thank_you_box.text_frame
        thank_you_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        self.format_text_safely(
            thank_you_frame,
            "Thank You",
            60,
            bold=True,
            color=RGBColor(224, 107, 32),
            alignment=PP_ALIGN.CENTER
        )
        
        return slide
    
    def generate_presentation(self, filename=None):
        """Generate the complete PowerPoint presentation"""
        if filename is None:
            current_date = datetime.now().strftime("%d_%b_%Y_%H%M%S")
            random_value = hash(str(datetime.now())) % 10000
            filename = f"Insight_Report_{current_date}_{random_value}.pptx"
        
        logger.info("=== STARTING PRESENTATION GENERATION ===")
        start_time = time.time()
        
        # Create all slides
        try:
            logger.info("Creating title slide...")
            self.create_title_slide()
        except Exception as e:
            logger.error(f"Error creating title slide: {e}")
        
        try:
            logger.info("Creating summary slide...")
            self.create_summary_slide()
        except Exception as e:
            logger.error(f"Error creating summary slide: {e}")
        
        try:
            logger.info("Creating executive summary...")
            self.create_main_executive_summary_slide()
        except Exception as e:
            logger.error(f"Error creating executive summary: {e}")
        
        try:
            logger.info("Creating phase distribution...")
            self.create_phase_distribution_chart()
        except Exception as e:
            logger.error(f"Error creating phase chart: {e}")
        
        try:
            logger.info("Creating clinical trials tables...")
            self.create_clinical_trials_table()
        except Exception as e:
            logger.error(f"Error creating trials tables: {e}")
        
        try:
            logger.info("Creating events slide...")
            self.create_events_slide()
        except Exception as e:
            logger.error(f"Error creating events slide: {e}")
        
        try:
            logger.info("Creating sponsor slides...")
            self.create_sponsor_slides()
        except Exception as e:
            logger.error(f"Error creating sponsor slides: {e}")
        
        try:
            logger.info("Creating prompts slide...")
            self.create_prompts_slide()
        except Exception as e:
            logger.error(f"Error creating prompts slide: {e}")
        
        try:
            logger.info("Creating thank you slide...")
            self.create_thank_you_slide()
        except Exception as e:
            logger.error(f"Error creating thank you slide: {e}")
        
        # Save presentation
        filepath = os.path.join(self.temp_dir, filename)
        logger.info(f"Saving presentation to: {filepath}")
        
        try:
            if len(self.prs.slides) == 0:
                raise Exception("No slides created")
            
            self.prs.save(filepath)
            total_time = time.time() - start_time
            
            logger.info("=== PRESENTATION COMPLETE ===")
            logger.info(f"Total slides: {len(self.prs.slides)}")
            logger.info(f"Total time: {total_time:.2f}s")
            logger.info(f"File: {filepath}")
            
            return filepath
            
        except Exception as e:
            logger.error(f"Error saving: {e}")
            raise Exception(f"Failed to save: {e}")
    
    def cleanup(self):
        """Clean up temporary files"""
        import shutil
        try:
            shutil.rmtree(self.temp_dir)
            logger.info(f"Cleaned up: {self.temp_dir}")
        except Exception as e:
            logger.error(f"Error cleaning up: {e}")

def fetch_json_from_url(url):
    """Fetch JSON data from URL"""
    try:
        logger.info(f"Fetching JSON from: {url}")
        
        response = requests.get(
            url, 
            timeout=120,
            headers={
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
                'Accept': 'application/json,text/plain,*/*',
                'Accept-Encoding': 'gzip, deflate'
            },
            allow_redirects=True
        )
        response.raise_for_status()
        
        data = response.json()
        logger.info(f"Successfully fetched JSON")
        return data
        
    except requests.exceptions.Timeout:
        raise Exception(f"Timeout fetching JSON: {url}")
    except requests.exceptions.ConnectionError:
        raise Exception(f"Connection error: {url}")
    except requests.RequestException as e:
        raise Exception(f"Network error: {e}")
    except json.JSONDecodeError as e:
        raise Exception(f"Invalid JSON: {e}")
    except Exception as e:
        raise Exception(f"Unexpected error: {e}")

@app.route('/generate-ppt', methods=['POST'])
def generate_ppt_api():
    """API endpoint to generate PowerPoint"""
    request_id = getattr(request, 'request_id', 'unknown')
    generator = None
    
    try:
        logger.info(f"[{request_id}] === STARTING PPT GENERATION ===")
        
        data = request.get_json()
        
        if not data:
            logger.error(f"[{request_id}] No JSON data")
            return jsonify({'error': 'No JSON data provided'}), 400
        
        json_url = data.get('json_url')
        master_bg_url = data.get('master_bg_url', '')
        slide_bg_url = data.get('slide_bg_url', '')
        
        logger.info(f"[{request_id}] JSON URL: {json_url}")
        
        if not json_url:
            logger.error(f"[{request_id}] json_url missing")
            return jsonify({'error': 'json_url is required'}), 400
        
        if not json_url.startswith(('http://', 'https://')):
            logger.error(f"[{request_id}] Invalid URL")
            return jsonify({'error': 'json_url must be valid URL'}), 400
        
        logger.info(f"[{request_id}] Fetching JSON...")
        json_data = fetch_json_from_url(json_url)
        
        logger.info(f"[{request_id}] Creating generator...")
        generator = ClinicalTrialsPPTGenerator(
            json_data=json_data,
            slide_bg_url=slide_bg_url,
            master_bg_url=master_bg_url
        )
        
        logger.info(f"[{request_id}] Generating presentation...")
        output_filepath = generator.generate_presentation()
        
        logger.info(f"[{request_id}] Sending file...")
        return send_file(
            output_filepath,
            as_attachment=True,
            download_name=os.path.basename(output_filepath),
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )
        
    except Exception as e:
        logger.error(f"[{request_id}] ERROR: {str(e)}")
        
        import traceback
        logger.error(f"[{request_id}] Traceback:")
        for line in traceback.format_exc().splitlines():
            logger.error(f"[{request_id}] {line}")
        
        return jsonify({
            'error': str(e),
            'error_type': type(e).__name__,
            'timestamp': datetime.now().isoformat(),
            'request_id': request_id
        }), 500
    finally:
        if generator:
            generator.cleanup()

@app.route('/health', methods=['GET'])
def health_check():
    """Health check endpoint"""
    return jsonify({
        'status': 'healthy',
        'timestamp': datetime.now().isoformat(),
        'service': 'PowerPoint Generator API',
        'version': '2.0.0'
    })

@app.route('/', methods=['GET'])
def home():
    """Home endpoint"""
    return jsonify({
        'message': 'PowerPoint Generator API',
        'version': '2.0.0 - Fixed',
        'fixes': [
            'Executive summary proper pagination',
            'Prompts slide proper pagination',
            'Consistent font sizes (heading/subheading/paragraph)',
            'Phase chart 50% width with distinct colors',
            'Fixed sponsor about/clinical events overlap',
            'Fixed compound details overlap',
            'Conditional N values display'
        ],
        'endpoints': {
            'POST /generate-ppt': 'Generate PPT',
            'GET /health': 'Health check',
            'GET /': 'Documentation'
        }
    })

@app.errorhandler(413)
def request_entity_too_large(error):
    return jsonify({'error': 'File too large. Max 50MB.'}), 413

@app.errorhandler(404)
def not_found(error):
    return jsonify({'error': 'Endpoint not found'}), 404

@app.errorhandler(500)
def internal_error(error):
    return jsonify({'error': 'Internal server error'}), 500

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)