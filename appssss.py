#!/usr/bin/env python3
"""
Enhanced Clinical Trials PPT Generator with URL support
Usage: python enhanced_ppt_generator.py [json_url]
"""

import json
import os
import sys
import argparse
from datetime import datetime
from urllib.parse import urlparse
import requests
from io import BytesIO

# Import the original PPT generator components
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from PIL import Image

class EnhancedClinicalTrialsPPTGenerator:
    def __init__(self, json_data, slide_bg_url="", master_bg_url=""):
        """
        Initialize the PowerPoint generator
        
        Args:
            json_data: Dictionary containing the clinical trials data
            slide_bg_url: URL for slide background image
            master_bg_url: URL for master slide background image
        """
        self.data = json_data
        self.slide_bg_url = slide_bg_url
        self.master_bg_url = master_bg_url
        self.prs = Presentation()
        self.prs.slide_width = Inches(10)
        self.prs.slide_height = Inches(7.5)
        
        # Colors used in the presentation
        self.orange_color = RGBColor(213, 126, 0)  # FFD57E00
        self.light_yellow_color = RGBColor(255, 229, 153)  # FFE599
        self.blue_color = RGBColor(0, 0, 255)
        self.black_color = RGBColor(0, 0, 0)
    
    @staticmethod
    def download_json_from_url(url):
        """Download and parse JSON from URL"""
        try:
            print(f"Downloading JSON from: {url}")
            response = requests.get(url, timeout=30)
            response.raise_for_status()
            
            # Try to parse JSON
            json_data = response.json()
            print("✅ JSON downloaded and parsed successfully!")
            return json_data
            
        except requests.exceptions.RequestException as e:
            print(f"❌ Error downloading JSON: {e}")
            return None
        except json.JSONDecodeError as e:
            print(f"❌ Error parsing JSON: {e}")
            return None
        except Exception as e:
            print(f"❌ Unexpected error: {e}")
            return None
    
    def download_image(self, url, filename):
        """Download image from URL and save locally"""
        try:
            if url:
                print(f"Downloading image: {filename}")
                response = requests.get(url, timeout=10)
                if response.status_code == 200:
                    with open(filename, 'wb') as f:
                        f.write(response.content)
                    return filename
        except Exception as e:
            print(f"Warning: Could not download image {url}: {e}")
        return None
    
    def add_background_image(self, slide, image_path):
        """Add background image to slide"""
        if image_path and os.path.exists(image_path):
            try:
                # Get slide dimensions
                slide_width = self.prs.slide_width
                slide_height = self.prs.slide_height
                
                # Add image as background
                pic = slide.shapes.add_picture(image_path, 0, 0, slide_width, slide_height)
                # Move to back
                slide.shapes._spTree.remove(pic._element)
                slide.shapes._spTree.insert(2, pic._element)
            except Exception as e:
                print(f"Warning: Could not add background image: {e}")
    
    def create_title_slide(self):
        """Create the title slide"""
        slide_layout = self.prs.slide_layouts[6]  # Blank layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Download and add background
        slide_bg_path = None
        if self.slide_bg_url:
            slide_bg_path = self.download_image(self.slide_bg_url, "slide_bg.jpg")
            if slide_bg_path:
                self.add_background_image(slide, slide_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(1.5))
        title_frame = title_box.text_frame
        title_frame.text = "MedSphere Navigator Creation!"
        
        # Format title
        title_para = title_frame.paragraphs[0]
        title_para.alignment = PP_ALIGN.CENTER
        title_run = title_para.runs[0]
        title_run.font.size = Pt(26)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor(224, 107, 32)  # FFE06B20
        
        # Add date
        date_para = title_frame.add_paragraph()
        date_para.text = datetime.now().strftime("%Y-%m-%d")
        date_para.alignment = PP_ALIGN.CENTER
        date_run = date_para.runs[0]
        date_run.font.size = Pt(24)
        date_run.font.color.rgb = RGBColor(224, 107, 32)
        
        return slide
    
    def create_summary_slide(self):
        """Create summary slide with statistics boxes"""
        slide_layout = self.prs.slide_layouts[6]  # Blank layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        master_bg_path = None
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
        title_frame = title_box.text_frame
        title_frame.text = f"Market Insights Report Created on {datetime.now().strftime('%m/%d/%Y %H:%M')}"
        title_para = title_frame.paragraphs[0]
        title_para.alignment = PP_ALIGN.CENTER
        title_run = title_para.runs[0]
        title_run.font.size = Pt(20)
        title_run.font.bold = True
        title_run.font.color.rgb = self.black_color
        
        # Add scope description
        summary = self.data.get('summary', {})
        scope_text = f"Scope analysis: \n- {summary.get('scopetitle', 'Clinical trials analysis')}."
        
        scope_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(1))
        scope_frame = scope_box.text_frame
        scope_frame.text = scope_text
        scope_para = scope_frame.paragraphs[0]
        scope_para.alignment = PP_ALIGN.LEFT
        scope_run = scope_para.runs[0]
        scope_run.font.size = Pt(18)
        scope_run.font.color.rgb = self.black_color
        
        # Create summary boxes
        box_data = [
            {'count': summary.get('unique_sponsor_count', 0), 'label': 'Companies'},
            {'count': summary.get('unique_brand_count', 0), 'label': 'Brands'},
            {'count': summary.get('total_clinical_trials', 0), 'label': 'Trials'},
            {'count': summary.get('total_news_count', 0), 'label': 'News'},
            {'count': summary.get('total_earnings_calls', 0), 'label': 'Earning Calls'}
        ]
        
        # Position boxes in a 3x2 grid
        box_width = Inches(2.8)
        box_height = Inches(1.2)
        start_x = Inches(0.5)
        start_y = Inches(3)
        padding_x = Inches(0.3)
        padding_y = Inches(0.3)
        
        for i, box_info in enumerate(box_data):
            row = i // 3
            col = i % 3
            
            x = start_x + col * (box_width + padding_x)
            y = start_y + row * (box_height + padding_y)
            
            # Create box shape
            box_shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, x, y, box_width, box_height
            )
            
            # Format box
            box_shape.fill.solid()
            box_shape.fill.fore_color.rgb = self.orange_color
            box_shape.line.color.rgb = self.orange_color
            
            # Add text
            text_frame = box_shape.text_frame
            text_frame.clear()
            
            # Count paragraph
            count_para = text_frame.paragraphs[0]
            count_para.text = str(box_info['count'])
            count_para.alignment = PP_ALIGN.CENTER
            count_run = count_para.runs[0]
            count_run.font.size = Pt(28)
            count_run.font.bold = True
            count_run.font.color.rgb = self.light_yellow_color
            
            # Label paragraph
            label_para = text_frame.add_paragraph()
            label_para.text = box_info['label']
            label_para.alignment = PP_ALIGN.CENTER
            label_run = label_para.runs[0]
            label_run.font.size = Pt(14)
            label_run.font.color.rgb = self.light_yellow_color
            
            # Center text vertically
            text_frame.margin_top = Inches(0.1)
            text_frame.margin_bottom = Inches(0.1)
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        return slide
    
    def create_clinical_trials_table(self):
        """Create slides with clinical trials data in table format"""
        slides = []
        sponsors = self.data.get('sponsors', [])
        
        # Collect all trials
        all_trials = []
        for sponsor in sponsors:
            trials = sponsor.get('clinical_trials', [])
            for trial in trials:
                all_trials.append(trial)
        
        if not all_trials:
            print("No clinical trials data found")
            return slides
        
        max_rows_per_slide = 4
        trials_processed = 0
        
        while trials_processed < len(all_trials):
            slide_layout = self.prs.slide_layouts[6]
            slide = self.prs.slides.add_slide(slide_layout)
            slides.append(slide)
            
            # Add background
            master_bg_path = None
            if self.master_bg_url:
                master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
                if master_bg_path:
                    self.add_background_image(slide, master_bg_path)
            
            # Add title
            title_box = slide.shapes.add_textbox(Inches(1.5), Inches(0.2), Inches(7), Inches(0.6))
            title_frame = title_box.text_frame
            title_frame.text = f"Product/Compounds Overview"
            title_para = title_frame.paragraphs[0]
            title_para.alignment = PP_ALIGN.CENTER
            title_run = title_para.runs[0]
            title_run.font.size = Pt(18)
            title_run.font.bold = True
            title_run.font.color.rgb = self.black_color
            
            # Create table
            rows = min(max_rows_per_slide + 1, len(all_trials) - trials_processed + 1)  # +1 for header
            cols = 7
            table = slide.shapes.add_table(rows, cols, Inches(0.2), Inches(1), Inches(9.6), Inches(5.5)).table
            
            # Set column widths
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
                
                # Format header text
                paragraph = cell.text_frame.paragraphs[0]
                paragraph.alignment = PP_ALIGN.CENTER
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
                
                # Alternate row colors
                fill_color = RGBColor(211, 211, 211) if row_idx % 2 == 0 else RGBColor(255, 255, 255)
                
                # Fill row data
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
                    
                    # Format cell text
                    paragraph = cell.text_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    run = paragraph.runs[0]
                    run.font.size = Pt(10)
                    run.font.color.rgb = self.black_color
            
            trials_processed += max_rows_per_slide
        
        return slides
    
    def create_events_slide(self):
        """Create slide for upcoming events"""
        summary = self.data.get('summary', {})
        global_events = summary.get('globaleventArray', [])
        
        if not global_events:
            print("No events data found")
            return None
        
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        master_bg_path = None
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add title
        scope_title = summary.get('scopetitle', 'events')
        title_box = slide.shapes.add_textbox(Inches(1.5), Inches(0.3), Inches(7), Inches(0.6))
        title_frame = title_box.text_frame
        title_frame.text = f"Upcoming Events and Conferences for {scope_title}"
        title_para = title_frame.paragraphs[0]
        title_para.alignment = PP_ALIGN.LEFT
        title_run = title_para.runs[0]
        title_run.font.size = Pt(16)
        title_run.font.bold = True
        title_run.font.color.rgb = self.black_color
        
        # Add events
        y_offset = 1.2
        for event in global_events[:10]:  # Limit to first 10 events
            event_title = event.get('title', 'Event')
            event_url = event.get('url', '')
            
            event_box = slide.shapes.add_textbox(Inches(1.5), Inches(y_offset), Inches(7.5), Inches(0.4))
            event_frame = event_box.text_frame
            event_frame.text = f"• {event_title}"
            
            event_para = event_frame.paragraphs[0]
            event_para.alignment = PP_ALIGN.LEFT
            event_run = event_para.runs[0]
            event_run.font.size = Pt(12)
            event_run.font.color.rgb = self.black_color
            
            if event_url:
                try:
                    event_run.hyperlink.address = event_url
                    event_run.font.color.rgb = self.blue_color
                except:
                    pass
            
            y_offset += 0.4
        
        return slide
    
    def create_thank_you_slide(self):
        """Create thank you slide"""
        slide_layout = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add background
        master_bg_path = None
        if self.master_bg_url:
            master_bg_path = self.download_image(self.master_bg_url, "master_bg.jpg")
            if master_bg_path:
                self.add_background_image(slide, master_bg_path)
        
        # Add thank you text
        thank_you_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(2.5))
        thank_you_frame = thank_you_box.text_frame
        thank_you_frame.text = "Thank You"
        thank_you_para = thank_you_frame.paragraphs[0]
        thank_you_para.alignment = PP_ALIGN.CENTER
        thank_you_run = thank_you_para.runs[0]
        thank_you_run.font.size = Pt(60)
        thank_you_run.font.bold = True
        thank_you_run.font.color.rgb = RGBColor(224, 107, 32)  # FFE06B20
        
        # Center text vertically
        thank_you_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        return slide
    
    def generate_presentation(self, filename=None):
        """Generate the complete PowerPoint presentation"""
        if filename is None:
            current_date = datetime.now().strftime("%d_%b_%Y_%H%M%S")
            random_value = hash(str(datetime.now())) % 10000
            filename = f"Clinical_Trials_Report_{current_date}_{random_value}.pptx"
        
        print("Creating PowerPoint presentation...")
        
        # Create all slides in sequence
        print("📄 Creating title slide...")
        self.create_title_slide()
        
        print("📊 Creating summary slide...")
        self.create_summary_slide()
        
        print("📋 Creating clinical trials tables...")
        self.create_clinical_trials_table()
        
        print("🎯 Creating events slide...")
        self.create_events_slide()
        
        print("🙏 Creating thank you slide...")
        self.create_thank_you_slide()
        
        # Save presentation
        print(f"💾 Saving presentation as {filename}...")
        self.prs.save(filename)
        print(f"✅ Presentation saved successfully!")
        
        # Get file size
        file_size = os.path.getsize(filename) / (1024 * 1024)  # MB
        print(f"📁 File size: {file_size:.2f} MB")
        
        return filename

def check_dependencies():
    """Check if all required packages are installed"""
    missing_packages = []
    
    try:
        import pptx
    except ImportError:
        missing_packages.append("python-pptx")
    
    try:
        import PIL
    except ImportError:
        missing_packages.append("pillow")
    
    try:
        import requests
    except ImportError:
        missing_packages.append("requests")
    
    if missing_packages:
        print("❌ Missing required packages:")
        for pkg in missing_packages:
            print(f"   - {pkg}")
        print("\nInstall missing packages with:")
        print(f"pip install {' '.join(missing_packages)}")
        return False
    
    print("✅ All required packages are installed")
    return True

def create_sample_json_file():
    """Create a sample JSON file for testing"""
    sample_data = {
        "summary": {
            "scopetitle": "Sample Oncology Clinical Trials",
            "unique_sponsor_count": 2,
            "unique_brand_count": 3,
            "total_clinical_trials": 3,
            "total_news_count": 5,
            "total_earnings_calls": 2,
            "globaleventArray": [
                {
                    "title": "ASCO Annual Meeting 2025",
                    "url": "https://meetings.asco.org/am"
                },
                {
                    "title": "ESMO Congress 2025",
                    "url": "https://www.esmo.org/meetings/esmo-congress-2025"
                }
            ]
        },
        "sponsors": [
            {
                "sponsor_name": "Sample Pharma Inc.",
                "url": "https://www.example.com",
                "about": "A leading pharmaceutical company focused on oncology treatments.",
                "clinical_trials": [
                    {
                        "sponsor": "Sample Pharma Inc.",
                        "primary_brand": "SampleDrug-001",
                        "indication": "Lung Cancer",
                        "phase": "Phase III",
                        "startdate": "2023-01-15",
                        "enddate": "2025-12-31",
                        "expected_approval": "2026-Q2",
                        "nct_id": "NCT12345678",
                        "title": "Phase III Study of SampleDrug-001 in Advanced NSCLC",
                        "targetN": "500",
                        "currentN": "487",
                        "status": "Active, recruiting",
                        "location": "USA, Europe"
                    }
                ]
            }
        ]
    }
    
    filename = "sample_clinical_trials_data.json"
    with open(filename, 'w') as f:
        json.dump(sample_data, f, indent=2)
    
    print(f"✅ Created sample JSON file: {filename}")
    return filename

def main():
    """Main function"""
    parser = argparse.ArgumentParser(description='Generate PowerPoint presentation from Clinical Trials JSON data')
    parser.add_argument('json_source', nargs='?', help='JSON file path or URL')
    parser.add_argument('--output', '-o', help='Output PPTX filename')
    parser.add_argument('--slide-bg', help='Slide background image URL')
    parser.add_argument('--master-bg', help='Master background image URL')
    parser.add_argument('--create-sample', action='store_true', help='Create sample JSON file')
    
    args = parser.parse_args()
    
    print("🎯 Clinical Trials PowerPoint Generator")
    print("=" * 50)
    
    # Check dependencies
    if not check_dependencies():
        sys.exit(1)
    
    # Create sample if requested
    if args.create_sample:
        sample_file = create_sample_json_file()
        print(f"\nYou can now run: python {sys.argv[0]} {sample_file}")
        return
    
    # Determine JSON source
    if not args.json_source:
        print("❌ No JSON source provided!")
        print("Usage:")
        print(f"  python {sys.argv[0]} <json_file_or_url>")
        print(f"  python {sys.argv[0]} --create-sample  # Create sample file first")
        print("\nExamples:")
        print(f"  python {sys.argv[0]} data.json")
        print(f"  python {sys.argv[0]} https://example.com/data.json")
        sys.exit(1)
    
    # Load JSON data
    json_data = None
    
    # Check if it's a URL
    if args.json_source.startswith(('http://', 'https://')):
        json_data = EnhancedClinicalTrialsPPTGenerator.download_json_from_url(args.json_source)
    else:
        # It's a file path
        try:
            print(f"📂 Loading JSON from file: {args.json_source}")
            with open(args.json_source, 'r', encoding='utf-8') as f:
                json_data = json.load(f)
            print("✅ JSON loaded successfully!")
        except FileNotFoundError:
            print(f"❌ File not found: {args.json_source}")
            sys.exit(1)
        except json.JSONDecodeError as e:
            print(f"❌ Invalid JSON: {e}")
            sys.exit(1)
    
    if not json_data:
        print("❌ Failed to load JSON data")
        sys.exit(1)
    
    # Print data summary
    sponsors = json_data.get('sponsors', [])
    summary = json_data.get('summary', {})
    print(f"📊 Data Summary:")
    print(f"   - Sponsors: {len(sponsors)}")
    print(f"   - Total trials: {summary.get('total_clinical_trials', 0)}")
    print(f"   - Scope: {summary.get('scopetitle', 'N/A')}")
    
    try:
        # Create generator
        generator = EnhancedClinicalTrialsPPTGenerator(
            json_data=json_data,
            slide_bg_url=args.slide_bg or "",
            master_bg_url=args.master_bg or ""
        )
        
        # Generate presentation
        output_file = generator.generate_presentation(args.output)
        
        print(f"\n🎉 SUCCESS!")
        print(f"📄 PowerPoint presentation created: {output_file}")
        print(f"🗂️  Location: {os.path.abspath(output_file)}")
        
    except Exception as e:
        print(f"❌ Error generating presentation: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()
