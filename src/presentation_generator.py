from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.dml.color import RGBColor
from io import BytesIO
import random
from typing import List, Dict, Any, Optional
from src.llm_handler import SlideContent
from src.template_analyzer import TemplateInfo, TemplateLayout
import os
import tempfile

class PresentationGenerator:
    def __init__(self):
        self.temp_files = []  # Track temporary files for cleanup
    
    def create_presentation(self, slides: List[SlideContent], template_info: TemplateInfo, 
                          original_template_file) -> bytes:
        """Generate a PowerPoint presentation from slide content and template info"""
        
        try:
            # Load the original template as base
            template_bytes = original_template_file.getvalue()
            prs = Presentation(BytesIO(template_bytes))
            
            # Clear existing slides if any (safer approach)
            while len(prs.slides) > 0:
                try:
                    # Remove slides from the end to avoid index issues
                    slide_idx = len(prs.slides) - 1
                    slide = prs.slides[slide_idx]
                    
                    # Get the slide relationship ID
                    slide_part = slide.part
                    slide_rId = None
                    for rel in prs.part.rels.values():
                        if rel.target_part == slide_part:
                            slide_rId = rel.rId
                            break
                    
                    if slide_rId:
                        prs.part.drop_rel(slide_rId)
                    
                    # Remove from slide list
                    del prs.slides._sldIdLst[slide_idx]
                    
                except Exception as e:
                    print(f"Warning: Could not remove slide {slide_idx}: {e}")
                    break
            
            # Generate slides with forced positioning
            for slide_content in slides:
                self._add_slide(prs, slide_content, template_info)
            
            # CRITICAL: Apply final positioning and centering pass to all slides
            self._fix_all_slide_positioning_and_alignment(prs)
            
            # Save to bytes
            output_buffer = BytesIO()
            prs.save(output_buffer)
            output_buffer.seek(0)
            
            return output_buffer.getvalue()
            
        except Exception as e:
            # Fallback: create presentation from scratch
            return self._create_fallback_presentation(slides, template_info)
    
    def _add_slide(self, prs: Presentation, slide_content: SlideContent, 
                   template_info: TemplateInfo):
        """Add a single slide to the presentation"""
        
        try:
            # Select appropriate layout
            layout = self._select_layout(prs.slide_layouts, slide_content.slide_type, template_info.layouts)
            
            # Add slide
            slide = prs.slides.add_slide(layout)
            
            # Populate slide content
            self._populate_slide_content(slide, slide_content, template_info)
            
            # Apply styling
            self._apply_slide_styling(slide, template_info)
            
            # FINAL PASS: Ensure ALL text is center aligned (override any template settings)
            self._force_center_alignment(slide)
            
        except Exception as e:
            print(f"Error adding slide '{slide_content.title}': {e}")
            # Add basic slide as fallback
            try:
                layout = prs.slide_layouts[0]  # Use first available layout
                slide = prs.slides.add_slide(layout)
                self._add_basic_content(slide, slide_content)
                # Force center alignment even on fallback
                self._force_center_alignment(slide)
            except Exception as e2:
                print(f"Fallback slide creation failed: {e2}")
    
    def _select_layout(self, available_layouts, slide_type: str, 
                      template_layouts: List[TemplateLayout]):
        """Select the most appropriate layout for the slide type"""
        
        # Map slide types to layout preferences
        layout_preferences = {
            'title': lambda l: l.has_title and not l.has_content,
            'content': lambda l: l.has_title and l.has_content,
            'conclusion': lambda l: l.has_title and l.has_content
        }
        
        preference_func = layout_preferences.get(slide_type)
        
        if preference_func:
            # Find matching template layout
            for template_layout in template_layouts:
                if preference_func(template_layout):
                    try:
                        return available_layouts[template_layout.layout_id]
                    except IndexError:
                        continue
        
        # Fallback: return first available layout
        return available_layouts[0] if available_layouts else None
    
    def _populate_slide_content(self, slide, slide_content: SlideContent, 
                               template_info: TemplateInfo):
        """Populate slide with content based on placeholders"""
        
        try:
            # Handle title
            if slide_content.title:
                title_shape = self._find_title_placeholder(slide)
                if title_shape and title_shape.has_text_frame:
                    # Truncate title if too long
                    title_text = slide_content.title
                    if len(title_text) > 80:  # Reasonable title length
                        title_text = title_text[:77] + "..."
                    
                    title_shape.text_frame.text = title_text
                    self._format_title_text(title_shape, template_info.styles)
            
            # Handle content
            if slide_content.content:
                content_shape = self._find_content_placeholder(slide)
                if content_shape and content_shape.has_text_frame:
                    self._add_bullet_content(content_shape, slide_content.content, template_info.styles)
            
            # Add images if available and slide has image placeholders
            if template_info.images:
                self._add_template_images(slide, template_info.images)
                
        except Exception as e:
            print(f"Error populating slide content: {e}")
            # Fallback to basic content addition
            self._add_basic_content(slide, slide_content)
    
    def _find_title_placeholder(self, slide):
        """Find the title placeholder in a slide"""
        for shape in slide.shapes:
            if shape.has_text_frame and hasattr(shape, 'placeholder_format'):
                if shape.placeholder_format.type == 1:  # Title placeholder
                    return shape
        
        # Fallback: look for text boxes at top of slide
        title_candidates = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                if shape.top < Inches(2):  # Top 2 inches of slide
                    title_candidates.append(shape)
        
        if title_candidates:
            # Return the topmost text shape
            return min(title_candidates, key=lambda s: s.top)
        
        return None
    
    def _find_content_placeholder(self, slide):
        """Find the content placeholder in a slide"""
        for shape in slide.shapes:
            if shape.has_text_frame and hasattr(shape, 'placeholder_format'):
                if shape.placeholder_format.type == 2:  # Content placeholder
                    return shape
        
        # Fallback: look for largest text box
        content_candidates = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                content_candidates.append(shape)
        
        if content_candidates:
            # Return the largest text shape
            return max(content_candidates, key=lambda s: s.width * s.height)
        
        return None
    
    def _add_bullet_content(self, content_shape, content_points: List[str], styles):
        """Add bullet points to content shape"""
        
        text_frame = content_shape.text_frame
        text_frame.clear()  # Clear existing content
        
        # Set text frame properties
        try:
            text_frame.margin_left = Inches(0.5)
            text_frame.margin_right = Inches(0.5)
            text_frame.margin_top = Inches(0.25)
            text_frame.margin_bottom = Inches(0.25)
        except:
            pass
        
        # Validate and truncate content points
        content_points = self._validate_and_truncate_content(content_points)
        
        for i, point in enumerate(content_points):
            paragraph = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
            paragraph.text = point
            paragraph.level = 0  # Top level bullet
            
            # Set proper alignment for content - CENTER for professional look
            paragraph.alignment = PP_ALIGN.CENTER
            
            # Set paragraph spacing
            try:
                paragraph.space_before = Pt(6)
                paragraph.space_after = Pt(6)
            except:
                pass
            
            # Apply styling
            if paragraph.runs:
                run = paragraph.runs[0]
                if styles.body_font:
                    run.font.name = styles.body_font
                if styles.body_font_size:
                    run.font.size = Pt(styles.body_font_size)
                else:
                    run.font.size = Pt(18)  # Default size
                    
                if styles.body_color:
                    try:
                        color_hex = styles.body_color.replace('#', '')
                        if len(color_hex) == 6:
                            run.font.color.rgb = RGBColor.from_string(color_hex)
                    except:
                        pass
    
    def _format_title_text(self, title_shape, styles):
        """Apply formatting to title text"""
        
        if not title_shape.has_text_frame:
            return
        
        text_frame = title_shape.text_frame
        
        # Set text frame margins
        try:
            text_frame.margin_left = Inches(0.5)
            text_frame.margin_right = Inches(0.5)
            text_frame.margin_top = Inches(0.25)
            text_frame.margin_bottom = Inches(0.25)
        except:
            pass
        
        if not text_frame.paragraphs:
            return
            
        paragraph = text_frame.paragraphs[0]
        
        # Set paragraph alignment
        paragraph.alignment = PP_ALIGN.CENTER
        
        # Set paragraph spacing
        try:
            paragraph.space_before = Pt(0)
            paragraph.space_after = Pt(12)
        except:
            pass
        
        if not paragraph.runs:
            return
            
        run = paragraph.runs[0]
        
        # Apply title styling
        if styles.title_font:
            run.font.name = styles.title_font
        else:
            run.font.name = "Calibri"
            
        if styles.title_font_size:
            run.font.size = Pt(styles.title_font_size)
        else:
            run.font.size = Pt(36)  # Default title size
            
        if styles.title_color:
            try:
                color_hex = styles.title_color.replace('#', '')
                if len(color_hex) == 6:
                    run.font.color.rgb = RGBColor.from_string(color_hex)
            except:
                pass
        
        # Make title bold
        run.font.bold = True
    
    def _add_template_images(self, slide, template_images: List[Dict]):
        """Add images from template to slide if appropriate placeholders exist"""
        
        if not template_images:
            return
        
        # Look for image placeholders
        image_placeholders = []
        for shape in slide.shapes:
            if hasattr(shape, 'placeholder_format'):
                if shape.placeholder_format.type in [8, 18]:  # Picture placeholders
                    image_placeholders.append(shape)
        
        # Add random template images to placeholders
        for i, placeholder in enumerate(image_placeholders):
            if i < len(template_images):
                try:
                    image_data = template_images[i]['data']
                    
                    # Create temporary file for image
                    with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                        tmp_file.write(image_data)
                        tmp_file_path = tmp_file.name
                        self.temp_files.append(tmp_file_path)
                    
                    # Replace placeholder with image
                    slide.shapes.add_picture(
                        tmp_file_path,
                        placeholder.left,
                        placeholder.top,
                        placeholder.width,
                        placeholder.height
                    )
                    
                    # Remove the placeholder
                    element = placeholder.element
                    element.getparent().remove(element)
                    
                except Exception as e:
                    print(f"Error adding image: {e}")
                    continue
    
    def _apply_slide_styling(self, slide, template_info: TemplateInfo):
        """Apply template styling to the slide and FORCE center alignment"""
        
        try:
            # Apply background color if available
            if hasattr(slide, 'background') and template_info.styles.background_color:
                try:
                    color_hex = template_info.styles.background_color.replace('#', '')
                    if len(color_hex) == 6:
                        slide.background.fill.solid()
                        slide.background.fill.fore_color.rgb = RGBColor.from_string(color_hex)
                except:
                    pass
            
            # Apply theme colors to shapes
            theme_colors = list(template_info.theme_colors.values())
            if theme_colors:
                for shape in slide.shapes:
                    if hasattr(shape, 'fill') and shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                        try:
                            shape.fill.solid()
                            color_hex = random.choice(theme_colors).replace('#', '')
                            if len(color_hex) == 6:
                                shape.fill.fore_color.rgb = RGBColor.from_string(color_hex)
                        except:
                            pass
            
            # CRITICAL: Force CENTER alignment on ALL text after template styling
            self._force_center_alignment(slide)
                            
        except Exception as e:
            print(f"Error applying slide styling: {e}")
    
    def _force_center_alignment(self, slide):
        """Force CENTER alignment on ALL text in the slide, overriding any template settings"""
        
        try:
            for shape in slide.shapes:
                if hasattr(shape, 'text_frame') and shape.text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        if paragraph.text.strip():  # Only apply to non-empty paragraphs
                            paragraph.alignment = PP_ALIGN.CENTER
        except Exception as e:
            print(f"Error forcing center alignment: {e}")
    
    def _add_basic_content(self, slide, slide_content: SlideContent):
        """Fallback method to add properly positioned content when template parsing fails"""
        
        try:
            # PROPER POSITIONING: Calculate slide dimensions and safe areas
            slide_width = Inches(13.33)   # Standard 16:9 slide width
            slide_height = Inches(7.5)    # Standard 16:9 slide height
            
            header_space = Inches(0.8)    # Space for header
            footer_space = Inches(0.8)    # Space for footer  
            side_margins = Inches(1.0)    # Side margins
            
            content_top = header_space
            content_height = slide_height - header_space - footer_space
            content_left = side_margins
            content_width = slide_width - (2 * side_margins)
            
            # Try to find existing text shapes first
            title_added = False
            content_added = False
            
            for shape in slide.shapes:
                if shape.has_text_frame and not title_added:
                    shape.text_frame.text = slide_content.title
                    # Set title alignment and positioning
                    if shape.text_frame.paragraphs:
                        paragraph = shape.text_frame.paragraphs[0]
                        paragraph.alignment = PP_ALIGN.CENTER
                        if paragraph.runs:
                            run = paragraph.runs[0]
                            run.font.size = Pt(32)
                            run.font.bold = True
                    
                    # Reposition shape to avoid headers/footers
                    shape.left = content_left
                    shape.top = content_top
                    shape.width = content_width
                    shape.height = Inches(1.2)
                    
                    title_added = True
                elif shape.has_text_frame and not content_added:
                    # Add content as bullet points
                    text_frame = shape.text_frame
                    text_frame.clear()
                    
                    # Reposition content shape
                    content_box_top = content_top + Inches(1.5)  # Below title
                    shape.left = content_left
                    shape.top = content_box_top
                    shape.width = content_width
                    shape.height = content_height - Inches(1.5)
                    
                    # Set text frame properties
                    text_frame.margin_left = Inches(0.5)
                    text_frame.margin_right = Inches(0.5)
                    text_frame.margin_top = Inches(0.3)
                    text_frame.margin_bottom = Inches(0.3)
                    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                    
                    for i, point in enumerate(slide_content.content):
                        paragraph = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
                        paragraph.text = f"• {point}"
                        paragraph.level = 0
                        # CRITICAL: Set CENTER alignment for all content
                        paragraph.alignment = PP_ALIGN.CENTER
                        paragraph.space_before = Pt(8)
                        paragraph.space_after = Pt(8)
                        
                        if paragraph.runs:
                            run = paragraph.runs[0]
                            run.font.size = Pt(18)
                    
                    content_added = True
                    break
            
            # If no text shapes found, add properly positioned text boxes
            if not title_added:
                title_box = slide.shapes.add_textbox(
                    content_left, content_top, content_width, Inches(1.2)
                )
                title_frame = title_box.text_frame
                title_frame.text = slide_content.title
                title_frame.margin_left = Inches(0.2)
                title_frame.margin_right = Inches(0.2)
                title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                if title_frame.paragraphs:
                    paragraph = title_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.size = Pt(32)
                        run.font.bold = True
            
            if not content_added:
                content_box_top = content_top + Inches(1.5)
                content_box = slide.shapes.add_textbox(
                    content_left, content_box_top, content_width, content_height - Inches(1.5)
                )
                content_frame = content_box.text_frame
                content_frame.margin_left = Inches(0.5)
                content_frame.margin_right = Inches(0.5)
                content_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                for i, point in enumerate(slide_content.content):
                    paragraph = content_frame.paragraphs[0] if i == 0 else content_frame.add_paragraph()
                    paragraph.text = f"• {point}"
                    paragraph.alignment = PP_ALIGN.CENTER
                    paragraph.space_before = Pt(8)
                    paragraph.space_after = Pt(8)
                    
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.size = Pt(18)
            
        except Exception as e:
            print(f"Error in basic content addition: {e}")
    
    def _create_fallback_presentation(self, slides: List[SlideContent], 
                                    template_info: TemplateInfo) -> bytes:
        """Create a properly positioned presentation when template processing fails"""
        
        try:
            prs = Presentation()
            
            for slide_content in slides:
                # Use blank slide layout
                slide_layout = prs.slide_layouts[6]  # Blank layout
                slide = prs.slides.add_slide(slide_layout)
                
                # Set slide size (standard 16:9 is 13.33" x 7.5")
                slide_width = Inches(13.33)
                slide_height = Inches(7.5)
                
                # PROPER POSITIONING: Avoid headers and footers
                header_space = Inches(0.8)  # Space for header
                footer_space = Inches(0.8)  # Space for footer
                side_margins = Inches(1.0)   # Side margins
                
                # Calculate available content area
                content_top = header_space
                content_height = slide_height - header_space - footer_space
                content_left = side_margins
                content_width = slide_width - (2 * side_margins)
                
                # Add title with proper positioning
                title_height = Inches(1.2)
                title_box = slide.shapes.add_textbox(
                    content_left, content_top, content_width, title_height
                )
                title_frame = title_box.text_frame
                title_frame.text = slide_content.title
                title_frame.margin_left = Inches(0.2)
                title_frame.margin_right = Inches(0.2)
                title_frame.margin_top = Inches(0.1)
                title_frame.margin_bottom = Inches(0.1)
                title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                # Format title with CENTER alignment
                if title_frame.paragraphs:
                    paragraph = title_frame.paragraphs[0]
                    paragraph.alignment = PP_ALIGN.CENTER
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.size = Pt(32)
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(51, 51, 51)  # Dark gray
                
                # Add content with proper positioning (below title)
                content_box_top = content_top + title_height + Inches(0.3)
                content_box_height = content_height - title_height - Inches(0.3)
                
                content_box = slide.shapes.add_textbox(
                    content_left, content_box_top, content_width, content_box_height
                )
                content_frame = content_box.text_frame
                content_frame.margin_left = Inches(0.5)
                content_frame.margin_right = Inches(0.5)
                content_frame.margin_top = Inches(0.3)
                content_frame.margin_bottom = Inches(0.3)
                content_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                # Add content with CENTER alignment
                for i, point in enumerate(slide_content.content):
                    paragraph = content_frame.paragraphs[0] if i == 0 else content_frame.add_paragraph()
                    paragraph.text = f"• {point}"
                    paragraph.alignment = PP_ALIGN.CENTER  # CENTER align content
                    paragraph.space_before = Pt(8)
                    paragraph.space_after = Pt(8)
                    
                    if paragraph.runs:
                        run = paragraph.runs[0]
                        run.font.size = Pt(18)
                        run.font.color.rgb = RGBColor(51, 51, 51)  # Dark gray
            
            # Save to bytes
            output_buffer = BytesIO()
            prs.save(output_buffer)
            output_buffer.seek(0)
            
            return output_buffer.getvalue()
            
        except Exception as e:
            raise Exception(f"Failed to create fallback presentation: {str(e)}")
    
    def cleanup_temp_files(self):
        """Clean up temporary files"""
        for temp_file in self.temp_files:
            try:
                if os.path.exists(temp_file):
                    os.unlink(temp_file)
            except:
                pass
        self.temp_files.clear()
    
    def __del__(self):
        """Destructor to ensure temp files are cleaned up"""
        self.cleanup_temp_files()
    
    def _validate_and_truncate_content(self, content_points: List[str], max_points: int = 6, max_length: int = 150) -> List[str]:
        """Validate and truncate content to fit properly in slides with better sentence completion"""
        
        validated_content = []
        
        for i, point in enumerate(content_points):
            if i >= max_points:
                break
                
            # Check if content contains financial metrics - be more lenient with length
            has_financial_data = any(symbol in point for symbol in ['$', '%', 'billion', 'million', 'YoY', 'revenue', 'income'])
            
            # Use longer length limit for financial content
            effective_max_length = max_length + 50 if has_financial_data else max_length
            
            # Improved truncation logic to avoid content quality issues
            if len(point) > effective_max_length:
                # Try to break at sentence boundary first
                sentences = point.split('. ')
                truncated = ""
                for sentence in sentences:
                    if len(truncated + sentence + '. ') <= effective_max_length:
                        truncated += sentence + '. '
                    else:
                        break
                
                # If we got a good sentence break, use it
                if truncated and len(truncated.strip()) > effective_max_length * 0.7:
                    validated_content.append(truncated.strip())
                else:
                    # Fall back to word boundary breaking
                    truncated = point[:effective_max_length]
                    if ' ' in truncated:
                        # Break at last complete word
                        last_space = truncated.rfind(' ')
                        truncated = truncated[:last_space].strip()
                        # Don't add ... if it ends with punctuation
                        if not truncated.endswith(('.', '!', '?', ':')):
                            truncated += '.'
                    else:
                        truncated = point[:effective_max_length].strip() + '.'
                    validated_content.append(truncated)
            else:
                # Fix placeholder contact information
                if '@abc.xyz' in point:
                    point = point.replace('@abc.xyz', '@alphabet.com')
                validated_content.append(point)
        
        return validated_content
    
    def _fix_all_slide_positioning_and_alignment(self, prs):
        """Final pass to fix positioning and alignment on all slides"""
        
        print("🔧 Applying final positioning and alignment fixes...")
        
        # Standard slide dimensions (16:9)
        slide_width = Inches(13.33)
        slide_height = Inches(7.5)
        
        # Safe areas (avoid headers/footers)
        header_space = Inches(1.0)
        footer_space = Inches(1.0)
        side_margins = Inches(1.0)
        
        content_left = side_margins
        content_top = header_space
        content_width = slide_width - (2 * side_margins)
        content_height = slide_height - header_space - footer_space
        
        for slide_num, slide in enumerate(prs.slides, 1):
            print(f"  🔧 Fixing slide {slide_num}...")
            
            # Find title and content shapes
            title_shapes = []
            content_shapes = []
            
            for shape in slide.shapes:
                if hasattr(shape, 'text_frame') and shape.text_frame:
                    if shape.text_frame.text.strip():
                        # Heuristic: if text is short and contains no bullets, it's likely a title
                        text = shape.text_frame.text.strip()
                        if len(text) < 100 and '•' not in text and len(text.split('\n')) <= 2:
                            title_shapes.append(shape)
                        else:
                            content_shapes.append(shape)
            
            # Fix title positioning
            for i, title_shape in enumerate(title_shapes):
                title_height = Inches(1.5)
                title_top = content_top + (i * title_height)
                
                # Reposition title
                title_shape.left = content_left
                title_shape.top = title_top
                title_shape.width = content_width
                title_shape.height = title_height
                
                # Fix title text properties
                text_frame = title_shape.text_frame
                text_frame.margin_left = Inches(0.2)
                text_frame.margin_right = Inches(0.2)
                text_frame.margin_top = Inches(0.2)
                text_frame.margin_bottom = Inches(0.2)
                text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                # Force CENTER alignment for title
                for paragraph in text_frame.paragraphs:
                    paragraph.alignment = PP_ALIGN.CENTER
                    if paragraph.runs:
                        for run in paragraph.runs:
                            run.font.size = Pt(28)
                            run.font.bold = True
            
            # Fix content positioning
            for i, content_shape in enumerate(content_shapes):
                # Position content below title(s)
                title_space = len(title_shapes) * Inches(1.5)
                content_top_adjusted = content_top + title_space + Inches(0.3)
                content_height_adjusted = content_height - title_space - Inches(0.3)
                
                # Reposition content
                content_shape.left = content_left
                content_shape.top = content_top_adjusted
                content_shape.width = content_width
                content_shape.height = content_height_adjusted
                
                # Fix content text properties
                text_frame = content_shape.text_frame
                text_frame.margin_left = Inches(0.5)
                text_frame.margin_right = Inches(0.5)
                text_frame.margin_top = Inches(0.3)
                text_frame.margin_bottom = Inches(0.3)
                text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                
                # Force CENTER alignment for all content
                for paragraph in text_frame.paragraphs:
                    paragraph.alignment = PP_ALIGN.CENTER
                    paragraph.space_before = Pt(8)
                    paragraph.space_after = Pt(8)
                    if paragraph.runs:
                        for run in paragraph.runs:
                            run.font.size = Pt(18)
        
        print("  ✅ Final positioning and alignment fixes complete!")