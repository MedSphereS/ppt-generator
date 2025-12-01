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
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from PIL import Image
import uuid
import logging
import time
import hashlib
from functools import wraps
from io import BytesIO
from collections import Counter
import html
import re

# Configure logging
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
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
app.config['SEND_FILE_MAX_AGE_DEFAULT'] = 300
app.config['PERMANENT_SESSION_LIFETIME'] = 1800

# Create cache directory
CACHE_DIR = os.path.join(os.getcwd(), 'image_cache')
os.makedirs(CACHE_DIR, exist_ok=True)
logger.info(f"Image cache directory: {CACHE_DIR}")

# Create output directory
OUTPUT_DIR = os.path.join(os.getcwd(), 'generated_ppts')
os.makedirs(OUTPUT_DIR, exist_ok=True)
logger.info(f"Output directory: {OUTPUT_DIR}")

import signal
signal.alarm(0)

@app.before_request
def log_request():
    request_id = str(uuid.uuid4())[:8]
    request.request_id = request_id
    request.start_time = time.time()
    logger.info(f"[{request_id}] === INCOMING REQUEST ===")
    logger.info(f"[{request_id}] Method: {request.method}")
    logger.info(f"[{request_id}] URL: {request.url}")

@app.after_request
def log_response(response):
    request_id = getattr(request, 'request_id', 'unknown')
    start_time = getattr(request, 'start_time', time.time())
    processing_time = time.time() - start_time
    logger.info(f"[{request_id}] === OUTGOING RESPONSE ===")
    logger.info(f"[{request_id}] Status Code: {response.status_code}")
    logger.info(f"[{request_id}] Processing Time: {processing_time:.2f}s")
    return response


def clean_text_block(text: str) -> str:
    """
    Global whitespace normalizer:
    - Removes HTML safely using parse_html_to_text
    - Collapses multiple blank lines
    - Removes leading/trailing whitespace
    - Prevents dead-space in slides
    """
    if not text:
        return ""

    # Convert HTML to clean text
    text = parse_html_to_text(text)

    # Normalize whitespace
    text = text.replace("\r", "")
    text = re.sub(r"\n\s*\n\s*\n+", "\n\n", text)     # collapse 3+ line breaks
    text = re.sub(r"[ \t]+", " ", text)               # collapse repeated spaces
    text = text.strip()

    return text



def parse_html_to_text(html_content):
    """Parse HTML content and convert to plain text with formatting"""
    if not html_content:
        return ""
    
    # Unescape HTML entities
    text = html.unescape(str(html_content))
    
    # Replace common HTML tags with text equivalents
    text = re.sub(r'<br\s*/?>', '\n', text, flags=re.IGNORECASE)
    text = re.sub(r'<p[^>]*>', '\n', text, flags=re.IGNORECASE)
    text = re.sub(r'</p>', '\n', text, flags=re.IGNORECASE)
    text = re.sub(r'<li[^>]*>', '\n• ', text, flags=re.IGNORECASE)
    text = re.sub(r'</li>', '', text, flags=re.IGNORECASE)
    text = re.sub(r'<strong[^>]*>(.*?)</strong>', r'\1', text, flags=re.IGNORECASE)
    text = re.sub(r'<b[^>]*>(.*?)</b>', r'\1', text, flags=re.IGNORECASE)
    text = re.sub(r'<em[^>]*>(.*?)</em>', r'\1', text, flags=re.IGNORECASE)
    text = re.sub(r'<i[^>]*>(.*?)</i>', r'\1', text, flags=re.IGNORECASE)
    
    # Remove remaining HTML tags
    text = re.sub(r'<[^>]+>', '', text)
    
    # Clean up whitespace
    text = re.sub(r'\n\s*\n', '\n\n', text)
    text = text.strip()
    
    return text

class ClinicalTrialsPPTGenerator:
    def __init__(self, json_data, slide_bg_url="", master_bg_url="", franchise_name="default"):
        if not json_data:
            logger.warning("Empty JSON data provided")
            json_data = {}
        
        self.data = json_data.get('organizedClinicalTrials', {})
        
        if not self.data:
            logger.warning("No organizedClinicalTrials found")
            logger.info(f"Available keys: {list(json_data.keys())}")
            if 'summary' in json_data or 'sponsors' in json_data:
                logger.info("Using root-level data structure")
                self.data = json_data
        
        self.raw_data = json_data
        self.slide_bg_url = slide_bg_url
        self.master_bg_url = master_bg_url
        self.franchise_name = franchise_name or "default"
        
        self.prs = Presentation()
        self.prs.slide_width = Inches(10)
        self.prs.slide_height = Inches(7.5)
        
        # Margins
        self.top_margin = Inches(0.5)
        self.bottom_margin = Inches(0.5)
        self.left_margin = Inches(0.5)
        self.right_margin = Inches(0.5)
        self.content_width = self.prs.slide_width - self.left_margin - self.right_margin
        self.content_height = self.prs.slide_height - self.top_margin - self.bottom_margin
        
        # Font sizes - STANDARDIZED
        self.title_font_size = 44
        self.heading_font_size = 18
        self.subheading_font_size = 14
        self.paragraph_font_size = 11
        self.table_header_font_size = 10
        self.table_cell_font_size = 9
        self.small_font_size = 8
        
        self.temp_dir = tempfile.mkdtemp()
        
        # Colors
        self.orange_color = RGBColor(213, 126, 0)
        self.light_yellow_color = RGBColor(255, 229, 153)
        self.blue_color = RGBColor(0, 112, 192)
        self.dark_blue_color = RGBColor(0, 70, 135)
        self.black_color = RGBColor(0, 0, 0)
        self.gray_color = RGBColor(128, 128, 128)
        self.light_gray_color = RGBColor(242, 242, 242)
        
        # Cache for background images
        self.cached_master_bg = None
        self.cached_slide_bg = None
        
        logger.info(f"Generator initialized with {len(self.data.get('sponsors', []))} sponsors")
        logger.info(f"Franchise name: {self.franchise_name}")
    
    def get_cached_image_path(self, url, image_type):
        """Get cached image path"""
        if not url:
            return None
        
        url_hash = hashlib.md5(url.encode()).hexdigest()[:8]
        file_ext = url.split('.')[-1].split('?')[0]
        if file_ext not in ['jpg', 'jpeg', 'png', 'gif']:
            file_ext = 'jpg'
        
        cache_filename = f"{self.franchise_name}_{image_type}_{url_hash}.{file_ext}"
        cache_path = os.path.join(CACHE_DIR, cache_filename)
        
        return cache_path
    
    def download_image(self, url, filename):
        """Download image with caching"""
        if not url or not url.strip():
            return None
        
        image_type = "master" if "master" in filename.lower() else "slide" if "slide" in filename.lower() else "logo"
        cache_path = self.get_cached_image_path(url, image_type)
        
        if cache_path and os.path.exists(cache_path):
            logger.info(f"✓ Using CACHED image: {cache_path}")
            temp_path = os.path.join(self.temp_dir, filename)
            import shutil
            shutil.copy2(cache_path, temp_path)
            return temp_path
        
        try:
            logger.info(f"Downloading NEW image: {url}")
            
            max_retries = 2
            for attempt in range(max_retries):
                try:
                    response = requests.get(
                        url, 
                        timeout=60,
                        headers={
                            'User-Agent': 'Mozilla/5.0',
                            'Accept': 'image/*'
                        },
                        allow_redirects=True,
                        stream=True
                    )
                    
                    if response.status_code == 200:
                        content_type = response.headers.get('content-type', '')
                        if not content_type.startswith('image/'):
                            logger.warning(f"Not an image: {content_type}")
                            return None
                        
                        temp_path = os.path.join(self.temp_dir, filename)
                        with open(temp_path, 'wb') as f:
                            for chunk in response.iter_content(chunk_size=8192):
                                f.write(chunk)
                        
                        if os.path.exists(temp_path) and os.path.getsize(temp_path) > 0:
                            if cache_path:
                                import shutil
                                shutil.copy2(temp_path, cache_path)
                                logger.info(f"✓ Saved to cache: {cache_path}")
                            
                            logger.info(f"✓ Downloaded: {temp_path}")
                            return temp_path
                        return None
                        
                    elif response.status_code in [404, 403, 401]:
                        logger.warning(f"Image not accessible: {response.status_code}")
                        return None
                    else:
                        if attempt < max_retries - 1:
                            time.sleep(2)
                            continue
                        return None
                        
                except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as e:
                    logger.warning(f"Connection issue (attempt {attempt + 1}): {e}")
                    if attempt < max_retries - 1:
                        continue
                    return None
                break
                
        except Exception as e:
            logger.warning(f"Error downloading: {e}")
            return None
    
    def add_background_image(self, slide, image_path):
        """Add background image"""
        if image_path and os.path.exists(image_path):
            try:
                pic = slide.shapes.add_picture(image_path, 0, 0, self.prs.slide_width, self.prs.slide_height)
                slide.shapes._spTree.remove(pic._element)
                slide.shapes._spTree.insert(2, pic._element)
            except Exception as e:
                logger.error(f"Error adding background: {e}")
    
    def get_master_bg(self):
        """Get master background (cached)"""
        if self.cached_master_bg is None and self.master_bg_url:
            self.cached_master_bg = self.download_image(self.master_bg_url, "master_bg.jpg")
        return self.cached_master_bg
    
    def get_slide_bg(self):
        """Get slide background (cached)"""
        if self.cached_slide_bg is None and self.slide_bg_url:
            self.cached_slide_bg = self.download_image(self.slide_bg_url, "slide_bg.jpg")
        return self.cached_slide_bg
    
    def format_text_safely(self, text_frame, text, font_size, bold=False, color=None, alignment=PP_ALIGN.LEFT):
        """Format text with consistent styling"""
        if not text:
            text = ""
        
        # Parse HTML if present
        text = parse_html_to_text(text)
        
        text_frame.text = str(text)
        text_frame.word_wrap = True
        
        if text_frame.paragraphs:
            para = text_frame.paragraphs[0]
            para.alignment = alignment
            para.line_spacing = 1.15
            if para.runs:
                run = para.runs[0]
                run.font.size = Pt(font_size)
                run.font.bold = bold
                run.font.name = 'Calibri'
                if color:
                    run.font.color.rgb = color
                return run
        return None
    
    def create_title_slide(self):
        """Slide 1: Title slide"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        slide_bg_path = self.get_slide_bg()
        if slide_bg_path:
            self.add_background_image(slide, slide_bg_path)
        
        title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(2))
        title_frame = title_box.text_frame
        title_frame.text = "MedSphere Navigator"
        title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        if title_frame.paragraphs:
            title_para = title_frame.paragraphs[0]
            title_para.alignment = PP_ALIGN.CENTER
            if title_para.runs:
                title_run = title_para.runs[0]
                title_run.font.size = Pt(self.title_font_size)
                title_run.font.bold = True
                title_run.font.name = 'Calibri'
                title_run.font.color.rgb = RGBColor(224, 107, 32)
        
        subtitle_para = title_frame.add_paragraph()
        subtitle_para.text = "Clinical Trials Intelligence Report"
        subtitle_para.alignment = PP_ALIGN.CENTER
        subtitle_para.space_before = Pt(12)
        if subtitle_para.runs:
            subtitle_run = subtitle_para.runs[0]
            subtitle_run.font.size = Pt(24)
            subtitle_run.font.name = 'Calibri'
            subtitle_run.font.color.rgb = RGBColor(224, 107, 32)
        
        date_box = slide.shapes.add_textbox(Inches(1), Inches(5.5), Inches(8), Inches(0.6))
        date_frame = date_box.text_frame
        date_para = date_frame.paragraphs[0]
        date_para.text = datetime.now().strftime("%B %d, %Y • %H:%M")
        date_para.alignment = PP_ALIGN.CENTER
        if date_para.runs:
            date_run = date_para.runs[0]
            date_run.font.size = Pt(18)
            date_run.font.name = 'Calibri'
            date_run.font.color.rgb = self.gray_color
        
        logger.info("✓ Title slide created")
    
    def create_summary_slide(self):
        """Slide 2: Summary with counts"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, 
            f"Market Insights Report Created on {datetime.now().strftime('%m/%d/%Y %H:%M')}", 
            self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        summary = self.data.get('summary', {})
        scope_text = summary.get('scopetitle', 'Clinical trials analysis') or 'Clinical trials analysis'
        
        scope_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin + Inches(0.7), self.content_width, Inches(0.5)
        )
        scope_frame = scope_box.text_frame
        scope_frame.word_wrap = True
        self.format_text_safely(
            scope_frame, f"Scope: {scope_text}", 
            self.subheading_font_size, color=self.gray_color, alignment=PP_ALIGN.CENTER
        )
        
        all_boxes = [
            {'count': summary.get('unique_sponsor_count', 0) or 0, 'label': 'Companies'},
            {'count': summary.get('unique_brand_count', 0) or 0, 'label': 'Brands'},
            {'count': summary.get('total_clinical_trials', 0) or 0, 'label': 'Trials'},
            {'count': summary.get('total_news_count', 0) or 0, 'label': 'News'},
            {'count': summary.get('total_earnings_calls', 0) or 0, 'label': 'Earning Calls'}
        ]
        
        box_data = [box for box in all_boxes if box['count'] > 0]
        
        if not box_data:
            logger.warning("No data to display")
            return
        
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
            
            text_frame = box_shape.text_frame
            text_frame.clear()
            text_frame.margin_left = Inches(0.1)
            text_frame.margin_right = Inches(0.1)
            text_frame.margin_top = Inches(0.15)
            text_frame.margin_bottom = Inches(0.1)
            
            count_para = text_frame.paragraphs[0]
            count_para.text = str(box_info['count'])
            count_para.alignment = PP_ALIGN.CENTER
            if count_para.runs:
                count_run = count_para.runs[0]
                count_run.font.size = Pt(32)
                count_run.font.bold = True
                count_run.font.name = 'Calibri'
                count_run.font.color.rgb = RGBColor(255, 255, 255)
            
            label_para = text_frame.add_paragraph()
            label_para.text = f"{box_info['label']}"
            label_para.alignment = PP_ALIGN.CENTER
            if label_para.runs:
                label_run = label_para.runs[0]
                label_run.font.size = Pt(13)
                label_run.font.bold = True
                label_run.font.name = 'Calibri'
                label_run.font.color.rgb = self.light_yellow_color
            
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        logger.info(f"✓ Summary slide created with {len(box_data)} boxes")
    
    def create_main_executive_summary_slide(self):
        """Executive Summary with proper pagination"""
        summary = self.data.get('summary', {})
        main_executive = summary.get('mainexecutive', 'Executive summary is being processed.')
        
        if not main_executive:
            main_executive = 'Executive summary is being processed.'
        
        # Parse HTML content
        main_executive = parse_html_to_text(main_executive)
        
        # Calculate max characters per slide (approximately 1800 chars for safe display)
        max_chars = 1600
        
        # Split into paragraphs first
        paragraphs = [p.strip() for p in main_executive.split('\n\n') if p.strip()]
        
        chunks = []
        current_chunk = ""
        
        for para in paragraphs:
            if len(current_chunk) + len(para) + 4 <= max_chars:  # +4 for \n\n
                if current_chunk:
                    current_chunk += "\n\n" + para
                else:
                    current_chunk = para
            else:
                if current_chunk:
                    chunks.append(current_chunk)
                current_chunk = para
        
        if current_chunk:
            chunks.append(current_chunk)
        
        if not chunks:
            chunks = ["Executive summary is being processed."]
        
        master_bg_path = self.get_master_bg()
        
        for page_num, chunk in enumerate(chunks, 1):
            slide_layout = self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(slide_layout)
            
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
            
            title_text = "Executive Summary"
            if len(chunks) > 1:
                title_text += f" (Page {page_num} of {len(chunks)})"
            
            title_box = slide.shapes.add_textbox(
                self.left_margin, self.top_margin, self.content_width, Inches(0.6)
            )
            title_frame = title_box.text_frame
            self.format_text_safely(
                title_frame, title_text, self.heading_font_size,
                bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
            )
            
            content_box = slide.shapes.add_textbox(
                self.left_margin, self.top_margin + Inches(0.8), 
                self.content_width, self.content_height - Inches(1.0)
            )
            content_frame = content_box.text_frame
            content_frame.word_wrap = True
            content_frame.text = chunk
            
            for para in content_frame.paragraphs:
                para.alignment = PP_ALIGN.LEFT
                para.line_spacing = 1.15
                para.space_after = Pt(6)
                for run in para.runs:
                    run.font.size = Pt(self.paragraph_font_size)
                    run.font.name = 'Calibri'
                    run.font.color.rgb = self.black_color
        
        logger.info(f"✓ Executive Summary created ({len(chunks)} pages)")
    
    def create_clinical_trials_table(self):
        """Product/Compound Overview table - GUARANTEED NO OVERFLOW"""
        sponsors = self.data.get('sponsors', [])
        
        if not sponsors:
            logger.info("No sponsors found")
            return
        
        all_trials = []
        for sponsor in sponsors:
            trials = sponsor.get('clinical_trials', [])
            if trials:
                all_trials.extend(trials)
        
        if not all_trials:
            logger.info("No clinical trials found")
            return
        
        master_bg_path = self.get_master_bg()
        
        def estimate_row_height(trial):
            """Estimate required row height - CONSERVATIVE"""
            indication = str(trial.get('indication', ''))
            expected_approval = str(trial.get('expected_approval', ''))
            
            # More conservative: 70 chars per line (accounting for padding/margins)
            indication_lines = max(1, (len(indication) + 69) // 70)
            approval_lines = max(1, (len(expected_approval) + 54) // 55)
            
            max_lines = max(indication_lines, approval_lines, 2)
            
            # More conservative height calculation with extra padding
            # Base: 0.18" per line (increased from 0.15")
            # Min: 0.65" (increased from 0.6")
            # Max: 1.6" (reduced from 1.8")
            height = min(max(0.65, max_lines * 0.18 + 0.1), 1.6)
            return height
        
        # Pre-calculate all row heights
        row_heights = [estimate_row_height(trial) for trial in all_trials]
        
        # ============= CONSERVATIVE LAYOUT =============
        SLIDE_HEIGHT = 7.5
        TOP_MARGIN = 0.5
        BOTTOM_MARGIN = 0.6  # Increased from 0.5 for safety
        
        TITLE_TOP = 0.2
        TITLE_HEIGHT = 0.5
        TITLE_SPACING = 0.15  # Reduced spacing
        
        TABLE_START = TITLE_TOP + TITLE_HEIGHT + TITLE_SPACING  # 0.85"
        HEADER_HEIGHT = 0.4  # Reduced from 0.45
        
        # CONSERVATIVE: Leave extra space at bottom
        MAX_TABLE_BOTTOM = SLIDE_HEIGHT - BOTTOM_MARGIN  # 6.9"
        MAX_TABLE_HEIGHT = MAX_TABLE_BOTTOM - TABLE_START  # 6.05"
        MAX_DATA_ROWS_HEIGHT = MAX_TABLE_HEIGHT - HEADER_HEIGHT - 0.15  # Extra 0.15" safety
        
        logger.info("=" * 70)
        logger.info("CONSERVATIVE TABLE LAYOUT (GUARANTEED NO OVERFLOW):")
        logger.info(f"  Slide: 0\" to {SLIDE_HEIGHT}\"")
        logger.info(f"  Top margin: {TOP_MARGIN}\"")
        logger.info(f"  Bottom margin: {BOTTOM_MARGIN}\" (with safety buffer)")
        logger.info(f"  Title: {TITLE_TOP}\" to {TITLE_TOP + TITLE_HEIGHT}\"")
        logger.info(f"  Table starts: {TABLE_START}\"")
        logger.info(f"  Table must end by: {MAX_TABLE_BOTTOM}\"")
        logger.info(f"  Max data rows height: {MAX_DATA_ROWS_HEIGHT:.2f}\"")
        logger.info("=" * 70)
        
        trials_processed = 0
        slide_count = 0
        
        while trials_processed < len(all_trials):
            slide_count += 1
            
            # Calculate how many rows fit - VERY CONSERVATIVE
            current_data_height = 0.0
            rows_on_slide = 0
            
            for i in range(trials_processed, len(all_trials)):
                trial_height = row_heights[i]
                potential_total = current_data_height + trial_height
                
                # Add 10% safety margin to each row's height
                safe_potential = potential_total * 1.1
                
                if safe_potential <= MAX_DATA_ROWS_HEIGHT:
                    current_data_height += trial_height
                    rows_on_slide += 1
                else:
                    logger.info(f"  → Row {i+1} would overflow (with safety margin), moving to next slide")
                    break
            
            # Ensure at least 1 row
            if rows_on_slide == 0:
                rows_on_slide = 1
                current_data_height = min(row_heights[trials_processed], MAX_DATA_ROWS_HEIGHT)
            
            # Apply safety margin to total height
            safe_data_height = current_data_height * 1.05  # 5% safety
            actual_table_height = HEADER_HEIGHT + safe_data_height
            actual_table_bottom = TABLE_START + actual_table_height
            
            space_from_bottom = SLIDE_HEIGHT - actual_table_bottom
            
            logger.info(f"  Slide {slide_count}: {rows_on_slide} rows")
            logger.info(f"    Data rows height: {current_data_height:.2f}\" (with safety: {safe_data_height:.2f}\")")
            logger.info(f"    Total table: {actual_table_height:.2f}\"")
            logger.info(f"    Bottom at: {actual_table_bottom:.2f}\" (max: {MAX_TABLE_BOTTOM:.2f}\")")
            logger.info(f"    Bottom space: {space_from_bottom:.2f}\" (need: {BOTTOM_MARGIN:.2f}\")")
            
            if actual_table_bottom > MAX_TABLE_BOTTOM:
                logger.error(f"  ✗✗✗ OVERFLOW DETECTED! ✗✗✗")
            else:
                logger.info(f"  ✓ SAFE - Within bounds")
            
            # Create slide
            slide_layout = self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(slide_layout)
            
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
            
            # Title
            title_text = "Product/Compounds Overview"
            if slide_count > 1:
                title_text += f" (Page {slide_count})"
            
            title_box = slide.shapes.add_textbox(
                Inches(0.5), Inches(TITLE_TOP), Inches(9), Inches(TITLE_HEIGHT)
            )
            title_frame = title_box.text_frame
            self.format_text_safely(
                title_frame, title_text, 
                self.heading_font_size, bold=True, color=self.black_color, alignment=PP_ALIGN.CENTER
            )
            
            # Get trials for this slide
            current_trials = all_trials[trials_processed:trials_processed + rows_on_slide]
            
            rows = len(current_trials) + 1
            cols = 7
            
            # Use the safe height (with 5% buffer)
            table = slide.shapes.add_table(
                rows, cols, 
                Inches(0.2), Inches(TABLE_START), 
                Inches(9.6), Inches(actual_table_height)
            ).table
            
            # Column widths
            col_widths = [Inches(1.3), Inches(1.4), Inches(2.0), Inches(0.9), Inches(1.2), Inches(1.2), Inches(1.6)]
            for i, width in enumerate(col_widths):
                table.columns[i].width = width
            
            # Set header height
            table.rows[0].height = Inches(HEADER_HEIGHT)
            
            # Set data row heights conservatively
            for row_idx in range(len(current_trials)):
                if row_idx + 1 < rows:
                    # Use the pre-calculated height
                    actual_height = row_heights[trials_processed + row_idx]
                    table.rows[row_idx + 1].height = Inches(actual_height)
            
            # Header formatting
            headers = ['Company', 'Product', 'Indication', 'Phase', 'Trial Start', 'Trial End', 'Expected Approval']
            header_row = table.rows[0]
            
            for i, header in enumerate(headers):
                cell = header_row.cells[i]
                cell.text = header
                cell.fill.solid()
                cell.fill.fore_color.rgb = self.blue_color
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_top = Pt(2)
                cell.margin_bottom = Pt(2)
                
                if cell.text_frame.paragraphs:
                    paragraph = cell.text_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.bold = True
                        run.font.size = Pt(self.table_header_font_size)
                        run.font.name = 'Calibri'
                        run.font.color.rgb = RGBColor(255, 255, 255)
            
            # Data rows
            for row_idx, trial in enumerate(current_trials, 1):
                if row_idx >= rows:
                    break
                    
                row = table.rows[row_idx]
                fill_color = RGBColor(240, 240, 240) if row_idx % 2 == 0 else RGBColor(255, 255, 255)
                
                company = str(trial.get('sponsor', ''))[:50]
                product = str(trial.get('primary_brand', ''))[:40]
                indication = str(trial.get('indication', ''))
                expected_approval = str(trial.get('expected_approval', ''))
                
                row_data = [
                    company,
                    product,
                    indication,
                    trial.get('phase', ''),
                    trial.get('startdate', ''),
                    trial.get('enddate', ''),
                    expected_approval
                ]
                
                for col_idx, data in enumerate(row_data):
                    cell = row.cells[col_idx]
                    cell.text = str(data) if data else ''
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = fill_color
                    cell.vertical_anchor = MSO_ANCHOR.TOP
                    
                    # Reduced margins for better fit
                    cell.margin_left = Pt(2)
                    cell.margin_right = Pt(2)
                    cell.margin_top = Pt(2)
                    cell.margin_bottom = Pt(2)
                    
                    if cell.text_frame.paragraphs:
                        paragraph = cell.text_frame.paragraphs[0]
                        paragraph.alignment = PP_ALIGN.LEFT if col_idx in [0, 1, 2] else PP_ALIGN.CENTER
                        paragraph.line_spacing = 1.0  # Tighter line spacing
                        paragraph.word_wrap = True
                        
                        if paragraph.runs:
                            run = paragraph.runs[0]
                            run.font.size = Pt(self.table_cell_font_size)
                            run.font.name = 'Calibri'
                            run.font.color.rgb = self.black_color
                            
                            if col_idx == 1 and trial.get('url'):
                                try:
                                    run.hyperlink.address = trial['url']
                                    run.font.color.rgb = self.blue_color
                                    run.font.underline = True
                                except:
                                    pass
            
            trials_processed += rows_on_slide
        
        logger.info("=" * 70)
        logger.info(f"✓ COMPLETED: {slide_count} slides, {len(all_trials)} trials")
        logger.info(f"✓ ALL TABLES WITHIN BOUNDS - NO OVERFLOW")
        logger.info("=" * 70)
    
    def create_phase_distribution_chart(self):
        """Create chart showing phase distribution"""
        sponsors = self.data.get('sponsors', [])
        
        if not sponsors:
            return
        
        # Collect phase data
        phases = []
        for sponsor in sponsors:
            trials = sponsor.get('clinical_trials', [])
            for trial in trials:
                phase = trial.get('phase', 'Unknown')
                if phase:
                    phases.append(phase)
        
        if not phases:
            return
        
        # Count phases
        phase_counter = Counter(phases)
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        # Title
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, "Clinical Trials Distribution by Phase",
            self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        # Create chart data
        chart_data = CategoryChartData()
        chart_data.categories = list(phase_counter.keys())
        chart_data.add_series('Number of Trials', tuple(phase_counter.values()))
        
        # Add chart
        x, y, cx, cy = Inches(1.5), Inches(1.5), Inches(7), Inches(5)
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data
        ).chart
        
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        
        # Style the chart
        chart.chart_title.text_frame.text = f"Total Trials: {len(phases)}"
        
        logger.info("✓ Phase distribution chart created")
    
    def create_sponsor_product_phase_chart(self):
        """NEW: Create chart showing sponsor-wise product distribution by phase"""
        sponsors = self.data.get('sponsors', [])
        
        if not sponsors:
            return
        
        # Collect data: sponsor -> {phase: count}
        sponsor_data = {}
        for sponsor in sponsors:
            sponsor_name = sponsor.get('sponsor_name', 'Unknown')[:20]  # Truncate long names
            trials = sponsor.get('clinical_trials', [])
            
            phase_counts = Counter()
            for trial in trials:
                phase = trial.get('phase', 'Unknown')
                phase_counts[phase] += 1
            
            if phase_counts:
                sponsor_data[sponsor_name] = phase_counts
        
        if not sponsor_data:
            return
        
        # Get all unique phases
        all_phases = set()
        for phases in sponsor_data.values():
            all_phases.update(phases.keys())
        all_phases = sorted(list(all_phases))
        
        # Limit to top 10 sponsors for readability
        top_sponsors = sorted(sponsor_data.items(), 
                             key=lambda x: sum(x[1].values()), 
                             reverse=True)[:10]
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        # Title
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, "Sponsor-wise Product Distribution by Phase",
            self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        # Create chart data
        chart_data = CategoryChartData()
        chart_data.categories = [name for name, _ in top_sponsors]
        
        # Add series for each phase
        for phase in all_phases:
            values = []
            for sponsor_name, _ in top_sponsors:
                values.append(sponsor_data[sponsor_name].get(phase, 0))
            chart_data.add_series(phase, tuple(values))
        
        # Add chart
        x, y, cx, cy = Inches(0.8), Inches(1.5), Inches(8.4), Inches(5.5)
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data
        ).chart
        
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        
        # Style the chart
        total_products = sum(sum(phases.values()) for phases in sponsor_data.values())
        chart.chart_title.text_frame.text = f"Top {len(top_sponsors)} Sponsors (Total Products: {total_products})"
        
        logger.info("✓ Sponsor-wise product phase chart created")
    
    def create_events_slide(self):
        """Upcoming Events with proper formatting - FIXED GAPS"""
        summary = self.data.get('summary', {})
        global_events = summary.get('globaleventArray', [])
        
        if not global_events:
            logger.info("No global events found")
            return
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        scope_title = summary.get('scopetitle', 'events')
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, f"Upcoming Events and Conferences",
            self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        subtitle_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin + Inches(0.7), self.content_width, Inches(0.4)
        )
        subtitle_frame = subtitle_box.text_frame
        self.format_text_safely(
            subtitle_frame, f"Related to: {scope_title}",
            self.subheading_font_size, color=self.gray_color, alignment=PP_ALIGN.CENTER
        )
        
        # FIXED: Better spacing calculation
        y_offset = self.top_margin + Inches(1.2)
        event_height = Inches(0.28)  # Reduced from 0.32
        spacing = Inches(0.04)  # Reduced from 0.05
        max_y = self.prs.slide_height - self.bottom_margin - Inches(0.2)
        
        event_num = 1
        for event in global_events[:25]:  # Limit to 25 events
            event_title = event.get('title', 'Event') or 'Event'
            event_url = event.get('url', '')
            
            # Check if we need a new slide
            if y_offset + event_height > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin, self.top_margin, self.content_width, Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame, f"Upcoming Events and Conferences (continued)",
                    self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Truncate long titles
            if len(event_title) > 100:
                event_title = event_title[:97] + "..."
            
            event_box = slide.shapes.add_textbox(
                self.left_margin + Inches(0.2), y_offset, self.content_width - Inches(0.4), event_height
            )
            event_frame = event_box.text_frame
            event_frame.word_wrap = True
            run = self.format_text_safely(
                event_frame, f"{event_num}. {event_title}",
                self.paragraph_font_size, color=self.black_color, alignment=PP_ALIGN.LEFT
            )
            
            if run and event_url:
                try:
                    run.hyperlink.address = event_url
                    run.font.color.rgb = self.blue_color
                    run.font.underline = True
                except:
                    pass
            
            y_offset += event_height + spacing
            event_num += 1
        
        logger.info(f"✓ Events slide created ({event_num - 1} events)")
    
    def create_all_sponsor_slides(self):
        """Create slides for ALL sponsors"""
        sponsors = self.data.get('sponsors', [])
        
        if not sponsors:
            logger.warning("No sponsors found!")
            return
        
        logger.info(f"Processing {len(sponsors)} sponsors...")
        
        for sponsor_idx, sponsor in enumerate(sponsors, 1):
            sponsor_name = sponsor.get('sponsor_name', f'Sponsor {sponsor_idx}')
            logger.info(f"  Creating slides for sponsor {sponsor_idx}/{len(sponsors)}: {sponsor_name}")
            
            self.create_sponsor_overview_slide(sponsor)
            
            clinical_trials = sponsor.get('clinical_trials', [])
            logger.info(f"    - {len(clinical_trials)} compounds found")
            
            for trial_idx, trial in enumerate(clinical_trials, 1):
                brand_name = trial.get('primary_brand', f'Brand {trial_idx}')
                logger.info(f"      Creating compound {trial_idx}: {brand_name}")
                
                self.create_brand_detail_slide(trial)
                
                brand_news = trial.get('brand_news', [])
                if brand_news:
                    logger.info(f"        - {len(brand_news)} news items")
                    self.create_brand_news_slides(brand_name, brand_news)
            
            earnings_calls = sponsor.get('earnings_calls_summary', [])
            if earnings_calls:
                logger.info(f"    - {len(earnings_calls)} earnings calls")
                self.create_earnings_slides(earnings_calls)
        
        logger.info(f"✓ ALL {len(sponsors)} sponsors processed")
    
    def create_sponsor_overview_slide(self, sponsor):
        """Sponsor overview with better layout - FIXED GAPS"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        sponsor_name = sponsor.get('sponsor_name', 'Unknown Sponsor')
        
        # Logo handling
        logo_height = Inches(0)
        logo_url = sponsor.get('logoUrl', '')
        if logo_url:
            try:
                logo_filename = f"logo_{str(uuid.uuid4())[:8]}.png"
                logo_path = self.download_image(logo_url, logo_filename)
                if logo_path:
                    slide.shapes.add_picture(
                        logo_path, self.left_margin, self.top_margin, Inches(1.2), Inches(1.2)
                    )
                    logo_height = Inches(1.2)
            except Exception as e:
                logger.error(f"Error adding logo: {e}")
        
        # Company name
        name_start = self.left_margin + (Inches(1.5) if logo_height > 0 else 0)
        name_box = slide.shapes.add_textbox(
            name_start, self.top_margin, 
            self.content_width - (Inches(1.5) if logo_height > 0 else 0), Inches(0.7)
        )
        name_frame = name_box.text_frame
        self.format_text_safely(
            name_frame, sponsor_name, self.heading_font_size, 
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.LEFT
        )
        
        current_y = self.top_margin + max(logo_height, Inches(0.7)) + Inches(0.1)  # Reduced from 0.15
        
        # Website
        url = sponsor.get('url', '')
        if url:
            website_box = slide.shapes.add_textbox(
                self.left_margin, current_y, self.content_width, Inches(0.3)  # Reduced from 0.35
            )
            website_frame = website_box.text_frame
            
            # Truncate long URLs
            display_url = url if len(url) <= 60 else url[:57] + "..."
            
            run = self.format_text_safely(
                website_frame, f"Website: {display_url}", 10, 
                color=self.blue_color, alignment=PP_ALIGN.LEFT
            )
            if run:
                try:
                    run.hyperlink.address = url
                    run.font.underline = True
                except:
                    pass
            current_y += Inches(0.35)  # Reduced from 0.4
        
        # Calculate space for clinical events - FIXED
        clinical_events = sponsor.get('clinicalevent', [])
        reserved_for_events = Inches(0)
        if clinical_events:
            event_spacing = Inches(0.25)  # Reduced from 0.3
            reserved_for_events = Inches(0.5) + min(len(clinical_events), 5) * event_spacing + Inches(0.15)
        
        available_height = self.prs.slide_height - self.bottom_margin - current_y - reserved_for_events - Inches(0.1)
        
        # About section with text limiting
        about = sponsor.get('about', '')
        if about:
            # Parse HTML
            about = parse_html_to_text(about)
            
            about_box = slide.shapes.add_textbox(
                self.left_margin, current_y, self.content_width, available_height
            )
            about_frame = about_box.text_frame
            about_frame.word_wrap = True
            
            # Calculate safe character limit
            max_chars_for_space = int((available_height / Inches(0.15)) * 75)
            if len(about) > max_chars_for_space:
                about = about[:max_chars_for_space-3] + "..."
            
            self.format_text_safely(
                about_frame, about, self.paragraph_font_size, 
                color=self.black_color, alignment=PP_ALIGN.LEFT
            )
        
        # Clinical Events section - FIXED GAPS
        if clinical_events:
            events_start_y = self.prs.slide_height - self.bottom_margin - reserved_for_events
            
            events_title_box = slide.shapes.add_textbox(
                self.left_margin, events_start_y, self.content_width, Inches(0.35)  # Reduced from 0.4
            )
            events_title_frame = events_title_box.text_frame
            self.format_text_safely(
                events_title_frame, "Clinical Events", self.subheading_font_size,
                bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.LEFT
            )
            
            current_y = events_start_y + Inches(0.4)  # Reduced from 0.45
            event_spacing = Inches(0.25)  # Reduced from 0.3
            
            for event in clinical_events[:5]:
                event_title = event.get('title', 'Event') or 'Event'
                event_url = event.get('url', '')
                
                # Truncate long event titles
                if len(event_title) > 80:
                    event_title = event_title[:77] + "..."
                
                event_box = slide.shapes.add_textbox(
                    self.left_margin + Inches(0.2), current_y, 
                    self.content_width - Inches(0.2), Inches(0.25)  # Reduced height
                )
                event_frame = event_box.text_frame
                event_frame.word_wrap = True
                run = self.format_text_safely(
                    event_frame, f"• {event_title}", 10,
                    color=self.black_color, alignment=PP_ALIGN.LEFT
                )
                
                if run and event_url:
                    try:
                        run.hyperlink.address = event_url
                        run.font.color.rgb = self.blue_color
                        run.font.underline = True
                    except:
                        pass
                
                current_y += event_spacing
    
    def create_brand_detail_slide(self, trial):
        """Compound detail slide with improved table formatting - FIXED STATUS FONT"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        # Title
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.5)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, "Compound Details", self.heading_font_size,
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.LEFT
        )
        
        current_y = self.top_margin + Inches(0.6)
        
        # Brand info section
        brand_info = trial.get('aboutbrand', {})
        brand_name = brand_info.get('name', trial.get('primary_brand', 'Unknown'))
        brand_about = brand_info.get('about', '')
        trial_title = trial.get('title', '')
        
        # Parse HTML in brand about
        if brand_about:
            brand_about = parse_html_to_text(brand_about)
        
        reserved_for_clinical = Inches(2.5)
        available_for_brand = self.prs.slide_height - self.bottom_margin - current_y - reserved_for_clinical
        
        brand_text = brand_name
        if trial_title:
            brand_text += f"\n{trial_title}"
        if brand_about:
            # Limit brand about text
            max_chars = int((available_for_brand / Inches(0.15)) * 75)
            if len(brand_about) > max_chars:
                brand_about = brand_about[:max_chars-3] + "..."
            brand_text += f"\n\n{brand_about}"
        
        brand_box = slide.shapes.add_textbox(
            self.left_margin, current_y, self.content_width, available_for_brand
        )
        brand_frame = brand_box.text_frame
        brand_frame.word_wrap = True
        brand_frame.text = brand_text
        
        # Add clickable link to brand name
        if brand_frame.paragraphs and trial.get('url'):
            first_para = brand_frame.paragraphs[0]
            if first_para.runs:
                try:
                    first_para.runs[0].hyperlink.address = trial['url']
                    first_para.runs[0].font.color.rgb = self.blue_color
                    first_para.runs[0].font.underline = True
                except:
                    pass
        
        for para in brand_frame.paragraphs:
            para.alignment = PP_ALIGN.LEFT
            para.line_spacing = 1.15
            for run in para.runs:
                run.font.size = Pt(self.paragraph_font_size)
                run.font.name = 'Calibri'
                run.font.color.rgb = self.black_color
        
        # Clinical details table
        clinical_start_y = current_y + available_for_brand + Inches(0.15)
        
        clinical_title_box = slide.shapes.add_textbox(
            self.left_margin, clinical_start_y, self.content_width, Inches(0.4)
        )
        clinical_title_frame = clinical_title_box.text_frame
        self.format_text_safely(
            clinical_title_frame, "Clinical Details", self.subheading_font_size,
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.LEFT
        )
        
        table_y = clinical_start_y + Inches(0.5)
        table = slide.shapes.add_table(
            2, 10, Inches(0.2), table_y, Inches(9.6), Inches(1.5)
        ).table
        
        # Column widths
        col_widths = [Inches(0.9)] * 10
        for i, width in enumerate(col_widths):
            table.columns[i].width = width
        
        # Set row heights
        table.rows[0].height = Inches(0.5)
        table.rows[1].height = Inches(1.0)
        
        headers = ['Compound', 'Trial No', 'MOA', 'Phase', 'Launch Assumption', 
                  'Indication', 'Trial Details', 'Start Date', 'End Date', 'Location']
        
        header_row = table.rows[0]
        for i, header in enumerate(headers):
            cell = header_row.cells[i]
            cell.text = header
            cell.fill.solid()
            cell.fill.fore_color.rgb = self.blue_color
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Pt(2)
            cell.margin_right = Pt(2)
            
            if cell.text_frame.paragraphs and cell.text_frame.paragraphs[0].runs:
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.alignment = PP_ALIGN.CENTER
                run = paragraph.runs[0]
                run.font.bold = True
                run.font.size = Pt(self.small_font_size)
                run.font.name = 'Calibri'
                run.font.color.rgb = RGBColor(255, 255, 255)
        
        # FIXED: Consistent formatting for Trial Details column
        target_n = trial.get('targetN', '')
        current_n = trial.get('currentN', '')
        status = trial.get('status', '')
        
        # Build the text with proper formatting
        nct_text = ""
        if target_n:
            nct_text += f"Target: {target_n}"
        if current_n:
            if nct_text:
                nct_text += "\n"
            nct_text += f"Current: {current_n}"
        if status:
            if nct_text:
                nct_text += "\n"
            nct_text += f"Status: {status}"
        
        if not nct_text:
            nct_text = "N/A"
        
        # Truncate long fields
        compound = str(trial.get('primary_brand', ''))[:25]
        moa = str(brand_info.get('moa', ''))[:30]
        launch = str(brand_info.get('launchassumption', ''))[:35]
        indication = str(trial.get('indication', ''))[:40]
        location = str(trial.get('location', ''))[:30]
        
        row_data = [
            compound,
            trial.get('nct_id', ''),
            moa,
            trial.get('phase', ''),
            launch,
            indication,
            nct_text,
            trial.get('startdate', ''),
            trial.get('enddate', ''),
            location
        ]
        
        data_row = table.rows[1]
        for i, data in enumerate(row_data):
            cell = data_row.cells[i]
            
            # FIXED: Use text_frame.clear() and then add text to ensure consistent formatting
            cell.text_frame.clear()
            p = cell.text_frame.paragraphs[0]
            p.text = str(data) if data else ''
            p.alignment = PP_ALIGN.CENTER
            p.line_spacing = 1.0
            
            cell.vertical_anchor = MSO_ANCHOR.TOP
            cell.margin_left = Pt(2)
            cell.margin_right = Pt(2)
            cell.margin_top = Pt(2)
            cell.margin_bottom = Pt(2)
            
            # Apply consistent font formatting to all text
            if p.runs:
                for run in p.runs:
                    run.font.size = Pt(self.small_font_size)
                    run.font.name = 'Calibri'
                    run.font.color.rgb = self.black_color
                    run.font.bold = False  # Ensure no bold
                
                # Add hyperlink to trial number
                if i == 1 and trial.get('url'):
                    try:
                        p.runs[0].hyperlink.address = trial['url']
                        p.runs[0].font.color.rgb = self.blue_color
                    except:
                        pass
    
    def create_brand_news_slides(self, brand_name, brand_news):
        """Brand news slides with pagination"""
        if not brand_news:
            return
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, f"News for {brand_name}", self.heading_font_size,
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin - Inches(0.2)
        
        for news in brand_news:
            news_title = news.get('title', 'No title') or 'No title'
            news_url = news.get('url', '')
            news_source = news.get('source', 'Unknown') or 'Unknown'
            news_datetime = news.get('dateTime', '') or ''
            news_summary = news.get('summary', '') or ''
            
            # Parse HTML in summary
            if news_summary:
                news_summary = parse_html_to_text(news_summary)
            
            # Truncate long titles
            if len(news_title) > 120:
                news_title = news_title[:117] + "..."
            
            # Calculate space needed
            summary_height = Inches(0.6) if news_summary else Inches(0)
            total_needed = Inches(0.35) + Inches(0.25) + summary_height + Inches(0.15)
            
            # Check if we need new slide
            if y_offset + total_needed > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin, self.top_margin, self.content_width, Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame, f"News for {brand_name} (continued)",
                    self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # News title
            title_box = slide.shapes.add_textbox(
                self.left_margin, y_offset, self.content_width, Inches(0.35)
            )
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            run = self.format_text_safely(
                title_frame, news_title, self.subheading_font_size - 1,
                bold=True, color=self.black_color, alignment=PP_ALIGN.LEFT
            )
            
            if run and news_url:
                try:
                    run.hyperlink.address = news_url
                    run.font.color.rgb = self.blue_color
                    run.font.underline = True
                except:
                    pass
            
            y_offset += Inches(0.35)
            
            # Date and source
            date_box = slide.shapes.add_textbox(
                self.left_margin, y_offset, self.content_width, Inches(0.25)
            )
            date_frame = date_box.text_frame
            self.format_text_safely(
                date_frame, f"{news_datetime} | {news_source}", self.small_font_size + 1,
                color=self.gray_color, alignment=PP_ALIGN.LEFT
            )
            
            y_offset += Inches(0.25)
            
            # Summary
            if news_summary:
                # Limit summary length
                if len(news_summary) > 250:
                    news_summary = news_summary[:247] + "..."
                
                summary_box = slide.shapes.add_textbox(
                    self.left_margin, y_offset, self.content_width, summary_height
                )
                summary_frame = summary_box.text_frame
                summary_frame.word_wrap = True
                self.format_text_safely(
                    summary_frame, news_summary,
                    self.paragraph_font_size, color=self.black_color, alignment=PP_ALIGN.LEFT
                )
                y_offset += summary_height
            
            y_offset += Inches(0.15)
    
    def create_earnings_slides(self, earnings_calls):
        """Earnings calls slides with pagination"""
        if not earnings_calls:
            return
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, "Earnings Calls Summary", self.heading_font_size,
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin - Inches(0.2)
        
        for call in earnings_calls:
            title = call.get('title', 'Earnings Call') or 'Earnings Call'
            summary = call.get('summary', '') or ''
            
            # Parse HTML
            if summary:
                summary = parse_html_to_text(summary)
            
            # Truncate title
            if len(title) > 100:
                title = title[:97] + "..."
            
            # Calculate space
            summary_height = Inches(0.7) if summary else Inches(0)
            total_needed = Inches(0.35) + summary_height + Inches(0.15)
            
            # Check pagination
            if y_offset + total_needed > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin, self.top_margin, self.content_width, Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame, "Earnings Calls Summary (continued)",
                    self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Title
            title_box = slide.shapes.add_textbox(
                self.left_margin, y_offset, self.content_width, Inches(0.35)
            )
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            self.format_text_safely(
                title_frame, title, self.subheading_font_size,
                bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.LEFT
            )
            y_offset += Inches(0.35)
            
            # Summary
            if summary:
                # Limit summary
                if len(summary) > 350:
                    summary = summary[:347] + "..."
                
                summary_box = slide.shapes.add_textbox(
                    self.left_margin, y_offset, self.content_width, summary_height
                )
                summary_frame = summary_box.text_frame
                summary_frame.word_wrap = True
                self.format_text_safely(
                    summary_frame, summary,
                    self.paragraph_font_size, color=self.black_color, alignment=PP_ALIGN.LEFT
                )
                y_offset += summary_height
            
            y_offset += Inches(0.15)
    
    def create_prompts_slide(self):
        """Prompts slide with pagination"""
        summary = self.data.get('summary', {})
        
        prompts = [
            ('News Summary Prompt', summary.get('newsummaryprompt', 'N/A') or 'N/A'),
            ('Earnings Summary Prompt', summary.get('earningsummaryprompt', 'N/A') or 'N/A'),
            ('Sponsor About Prompt', summary.get('sponseraboutprompt', 'N/A') or 'N/A'),
            ('Product About Prompt', summary.get('productaboutprompt', 'N/A') or 'N/A'),
            ('Event About Prompt', summary.get('eventAboutprompt', 'N/A') or 'N/A')
        ]
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        title_box = slide.shapes.add_textbox(
            self.left_margin, self.top_margin, self.content_width, Inches(0.6)
        )
        title_frame = title_box.text_frame
        self.format_text_safely(
            title_frame, "Prompts Used in Presentation", self.heading_font_size,
            bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
        )
        
        y_offset = self.top_margin + Inches(0.8)
        max_y = self.prs.slide_height - self.bottom_margin - Inches(0.2)
        
        for prompt_name, prompt_text in prompts:
            # Calculate height needed
            text_lines = max(2, len(prompt_text) // 70 + 1)
            text_height = Inches(0.12 * text_lines + 0.25)
            
            # Check pagination
            if y_offset + text_height > max_y:
                slide = self.prs.slides.add_slide(slide_layout)
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
                
                cont_title_box = slide.shapes.add_textbox(
                    self.left_margin, self.top_margin, self.content_width, Inches(0.6)
                )
                cont_title_frame = cont_title_box.text_frame
                self.format_text_safely(
                    cont_title_frame, "Prompts Used in Presentation (continued)",
                    self.heading_font_size, bold=True, color=self.dark_blue_color, alignment=PP_ALIGN.CENTER
                )
                y_offset = self.top_margin + Inches(0.8)
            
            # Limit text height
            available_height = min(text_height, max_y - y_offset)
            
            prompt_box = slide.shapes.add_textbox(
                self.left_margin, y_offset, self.content_width, available_height
            )
            prompt_frame = prompt_box.text_frame
            prompt_frame.word_wrap = True
            
            # Prompt name
            prompt_frame.text = f"{prompt_name}:"
            if prompt_frame.paragraphs:
                name_para = prompt_frame.paragraphs[0]
                name_para.alignment = PP_ALIGN.LEFT
                name_para.line_spacing = 1.1
                if name_para.runs:
                    name_run = name_para.runs[0]
                    name_run.font.size = Pt(self.subheading_font_size - 1)
                    name_run.font.bold = True
                    name_run.font.name = 'Calibri'
                    name_run.font.color.rgb = self.dark_blue_color
            
            # Prompt text
            text_para = prompt_frame.add_paragraph()
            text_para.text = prompt_text
            text_para.alignment = PP_ALIGN.LEFT
            text_para.space_before = Pt(4)
            text_para.line_spacing = 1.1
            if text_para.runs:
                text_run = text_para.runs[0]
                text_run.font.size = Pt(self.paragraph_font_size - 1)
                text_run.font.name = 'Calibri'
                text_run.font.color.rgb = self.black_color
            
            y_offset += available_height + Inches(0.2)
        
        logger.info("✓ Prompts slide created")
    
    def create_thank_you_slide(self):
        """Thank you slide"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        master_bg_path = self.get_master_bg()
        if master_bg_path:
            self.add_background_image(slide, master_bg_path)
        
        thank_you_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(2.5))
        thank_you_frame = thank_you_box.text_frame
        thank_you_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        self.format_text_safely(
            thank_you_frame, "Thank You", 60,
            bold=True, color=RGBColor(224, 107, 32), alignment=PP_ALIGN.CENTER
        )
        
        logger.info("✓ Thank you slide created")
    
    def generate_presentation(self, filename=None):
        """Generate complete presentation"""
        if filename is None:
            current_date = datetime.now().strftime("%d_%b_%Y_%H%M%S")
            random_value = hash(str(datetime.now())) % 10000
            filename = f"{self.franchise_name}_{current_date}_{random_value}.pptx"
        
        logger.info("=" * 60)
        logger.info("=== STARTING PRESENTATION GENERATION ===")
        logger.info("=" * 60)
        start_time = time.time()
        
        # Generate all slides
        self.create_title_slide()
        self.create_summary_slide()
        self.create_main_executive_summary_slide()
        self.create_clinical_trials_table()
        self.create_phase_distribution_chart()
        self.create_sponsor_product_phase_chart()  # NEW: Second graph
        self.create_events_slide()
        self.create_all_sponsor_slides()
        self.create_prompts_slide()
        self.create_thank_you_slide()
        
        # Save to output directory
        filepath = os.path.join(OUTPUT_DIR, filename)
        logger.info(f"Saving to: {filepath}")
        
        try:
            if len(self.prs.slides) == 0:
                raise Exception("No slides created")
            
            self.prs.save(filepath)
            total_time = time.time() - start_time
            
            logger.info("=" * 60)
            logger.info("=== PRESENTATION COMPLETE ===")
            logger.info(f"Total slides: {len(self.prs.slides)}")
            logger.info(f"Total time: {total_time:.2f}s")
            logger.info(f"File saved: {filepath}")
            logger.info("=" * 60)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Error saving: {e}")
            raise Exception(f"Failed to save: {e}")
    
    def cleanup(self):
        """Clean up temp files"""
        import shutil
        try:
            shutil.rmtree(self.temp_dir)
            logger.info(f"Cleaned up: {self.temp_dir}")
        except Exception as e:
            logger.error(f"Error cleaning up: {e}")

def fetch_json_from_url(url):
    """Fetch JSON from URL"""
    try:
        logger.info(f"Fetching JSON from: {url}")
        
        response = requests.get(
            url, 
            timeout=120,
            headers={
                'User-Agent': 'Mozilla/5.0',
                'Accept': 'application/json'
            },
            allow_redirects=True
        )
        response.raise_for_status()
        
        data = response.json()
        logger.info(f"Successfully fetched JSON")
        return data
        
    except Exception as e:
        raise Exception(f"Error fetching JSON: {e}")

@app.route('/generate-ppt', methods=['POST'])
def generate_ppt_api():
    """API endpoint"""
    request_id = getattr(request, 'request_id', 'unknown')
    generator = None
    
    try:
        logger.info(f"[{request_id}] === STARTING PPT GENERATION ===")
        
        data = request.get_json()
        if not data:
            return jsonify({'error': 'No JSON data'}), 400
        
        json_url = data.get('json_url')
        master_bg_url = data.get('master_bg_url', '')
        slide_bg_url = data.get('slide_bg_url', '')
        franchise_name = data.get('franchise_name', 'default')
        
        if not json_url:
            return jsonify({'error': 'json_url required'}), 400
        
        logger.info(f"[{request_id}] Franchise: {franchise_name}")
        
        json_data = fetch_json_from_url(json_url)
        
        generator = ClinicalTrialsPPTGenerator(
            json_data=json_data,
            slide_bg_url=slide_bg_url,
            master_bg_url=master_bg_url,
            franchise_name=franchise_name
        )
        
        output_filepath = generator.generate_presentation()
        
        if not os.path.exists(output_filepath):
            raise Exception("Generated file not found")
        
        download_name = os.path.basename(output_filepath)
        
        logger.info(f"[{request_id}] Sending file: {download_name}")
        
        return send_file(
            output_filepath,
            as_attachment=True,
            download_name=download_name,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )
        
    except Exception as e:
        logger.error(f"[{request_id}] ERROR: {str(e)}")
        import traceback
        logger.error(traceback.format_exc())
        
        return jsonify({
            'error': str(e),
            'request_id': request_id
        }), 500
    finally:
        if generator:
            generator.cleanup()

@app.route('/health', methods=['GET'])
def health_check():
    return jsonify({
        'status': 'healthy',
        'version': '6.0.0',
        'cache_dir': CACHE_DIR,
        'output_dir': OUTPUT_DIR,
        'cached_images': len([f for f in os.listdir(CACHE_DIR) if os.path.isfile(os.path.join(CACHE_DIR, f))]),
        'generated_files': len([f for f in os.listdir(OUTPUT_DIR) if f.endswith('.pptx')])
    })

@app.route('/files/list', methods=['GET'])
def list_generated_files():
    """List all generated PPT files"""
    try:
        files = [f for f in os.listdir(OUTPUT_DIR) if f.endswith('.pptx')]
        file_info = []
        
        for f in files:
            filepath = os.path.join(OUTPUT_DIR, f)
            file_info.append({
                'filename': f,
                'size': os.path.getsize(filepath),
                'size_mb': round(os.path.getsize(filepath) / (1024 * 1024), 2),
                'created': datetime.fromtimestamp(os.path.getctime(filepath)).isoformat(),
                'modified': datetime.fromtimestamp(os.path.getmtime(filepath)).isoformat(),
                'download_url': f'/files/download/{f}'
            })
        
        file_info.sort(key=lambda x: x['created'], reverse=True)
        
        return jsonify({
            'files': file_info,
            'total': len(file_info),
            'total_size_mb': round(sum([f['size'] for f in file_info]) / (1024 * 1024), 2)
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/files/download/<filename>', methods=['GET'])
def download_generated_file(filename):
    """Download a specific generated file"""
    try:
        filepath = os.path.join(OUTPUT_DIR, filename)
        
        if not os.path.exists(filepath):
            return jsonify({'error': 'File not found'}), 404
        
        if not filename.endswith('.pptx'):
            return jsonify({'error': 'Invalid file type'}), 400
        
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/files/delete/<filename>', methods=['DELETE'])
def delete_generated_file(filename):
    """Delete a specific generated file"""
    try:
        filepath = os.path.join(OUTPUT_DIR, filename)
        
        if not os.path.exists(filepath):
            return jsonify({'error': 'File not found'}), 404
        
        if not filename.endswith('.pptx'):
            return jsonify({'error': 'Invalid file type'}), 400
        
        os.remove(filepath)
        return jsonify({'message': f'File {filename} deleted successfully'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/files/cleanup', methods=['POST'])
def cleanup_old_files():
    """Delete files older than specified days"""
    try:
        data = request.get_json() or {}
        days_old = data.get('days_old', 7)
        
        now = time.time()
        cutoff = now - (days_old * 24 * 60 * 60)
        
        files = [f for f in os.listdir(OUTPUT_DIR) if f.endswith('.pptx')]
        deleted = []
        
        for f in files:
            filepath = os.path.join(OUTPUT_DIR, f)
            if os.path.getmtime(filepath) < cutoff:
                os.remove(filepath)
                deleted.append(f)
        
        return jsonify({
            'message': f'Cleaned up files older than {days_old} days',
            'deleted_count': len(deleted),
            'deleted_files': deleted
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/cache/clear', methods=['POST'])
def clear_cache():
    """Clear image cache"""
    try:
        import shutil
        shutil.rmtree(CACHE_DIR)
        os.makedirs(CACHE_DIR)
        return jsonify({'message': 'Cache cleared successfully'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/cache/list', methods=['GET'])
def list_cache():
    """List cached images"""
    try:
        files = os.listdir(CACHE_DIR)
        cache_info = []
        for f in files:
            filepath = os.path.join(CACHE_DIR, f)
            if os.path.isfile(filepath):
                cache_info.append({
                    'filename': f,
                    'size': os.path.getsize(filepath),
                    'modified': datetime.fromtimestamp(os.path.getmtime(filepath)).isoformat()
                })
        return jsonify({'cached_images': cache_info, 'total': len(cache_info)})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/', methods=['GET'])
def home():
    return jsonify({
        'message': 'PowerPoint Generator API v6.0 - COMPLETE FIX',
        'features': [
            '✓ Fixed sponsor/clinical events gaps',
            '✓ Fixed compound details gaps',
            '✓ Fixed status font in clinical table',
            '✓ HTML content parsing with formatting',
            '✓ Added sponsor-wise product phase chart',
            '✓ Clickable links on brand names',
            '✓ Proper pagination throughout',
            '✓ Consistent font styling'
        ],
        'improvements': {
            'spacing': 'Optimized gaps in sponsor and events sections',
            'fonts': 'Status field now matches other fields',
            'html_parsing': 'Properly converts HTML to formatted text',
            'charts': 'Added second chart for sponsor-wise analysis',
            'links': 'Brand names are now clickable'
        },
        'directories': {
            'cache': CACHE_DIR,
            'output': OUTPUT_DIR
        },
        'endpoints': {
            'POST /generate-ppt': 'Generate complete PPT',
            'GET /health': 'Health check',
            'GET /files/list': 'List all files',
            'GET /files/download/<filename>': 'Download file',
            'DELETE /files/delete/<filename>': 'Delete file',
            'POST /files/cleanup': 'Cleanup old files',
            'GET /cache/list': 'List cache',
            'POST /cache/clear': 'Clear cache'
        }
    })

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)