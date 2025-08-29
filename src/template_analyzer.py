from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
import zipfile
import xml.etree.ElementTree as ET
from typing import Dict, List, Any, Optional
from dataclasses import dataclass
from io import BytesIO
import os

@dataclass
class TemplateStyle:
    background_color: Optional[str] = None
    title_font: Optional[str] = None
    title_font_size: Optional[int] = None
    title_color: Optional[str] = None
    body_font: Optional[str] = None
    body_font_size: Optional[int] = None
    body_color: Optional[str] = None
    accent_colors: List[str] = None

@dataclass
class TemplateLayout:
    layout_name: str
    layout_id: int
    placeholders: Dict[int, str]  # placeholder_id -> type
    has_title: bool = False
    has_content: bool = False
    has_image: bool = False

@dataclass
class TemplateInfo:
    styles: TemplateStyle
    layouts: List[TemplateLayout]
    slide_master: Any
    images: List[Dict[str, Any]]
    theme_colors: Dict[str, str]

class TemplateAnalyzer:
    def __init__(self):
        self.supported_formats = ['.pptx', '.potx']
    
    def analyze_template(self, uploaded_file) -> TemplateInfo:
        """Analyze uploaded PowerPoint template and extract styling information"""
        
        # Create a temporary file from uploaded content
        file_bytes = uploaded_file.getvalue()
        
        try:
            # Load presentation
            prs = Presentation(BytesIO(file_bytes))
            
            # Extract various components
            styles = self._extract_styles(prs)
            layouts = self._extract_layouts(prs)
            images = self._extract_images(file_bytes)
            theme_colors = self._extract_theme_colors(prs)
            
            return TemplateInfo(
                styles=styles,
                layouts=layouts,
                slide_master=prs.slide_master if hasattr(prs, 'slide_master') else None,
                images=images,
                theme_colors=theme_colors
            )
            
        except Exception as e:
            raise Exception(f"Error analyzing template: {str(e)}")
    
    def _extract_styles(self, prs: Presentation) -> TemplateStyle:
        """Extract text and color styles from the presentation"""
        
        style = TemplateStyle()
        
        try:
            # Get slide master for default styles
            slide_master = prs.slide_master
            
            # Extract title styles
            for layout in prs.slide_layouts:
                for placeholder in layout.placeholders:
                    if placeholder.placeholder_format.type == 1:  # Title placeholder
                        if placeholder.has_text_frame:
                            text_frame = placeholder.text_frame
                            if text_frame.paragraphs:
                                para = text_frame.paragraphs[0]
                                if para.runs:
                                    run = para.runs[0]
                                    font = run.font
                                    
                                    if font.name:
                                        style.title_font = font.name
                                    if font.size:
                                        style.title_font_size = int(font.size.pt)
                                    if font.color and hasattr(font.color, 'rgb') and font.color.rgb:
                                        style.title_color = str(font.color.rgb)
                        break
                
                # Extract content/body styles
                for placeholder in layout.placeholders:
                    if placeholder.placeholder_format.type == 2:  # Content placeholder
                        if placeholder.has_text_frame:
                            text_frame = placeholder.text_frame
                            if text_frame.paragraphs:
                                para = text_frame.paragraphs[0]
                                if para.runs:
                                    run = para.runs[0]
                                    font = run.font
                                    
                                    if font.name:
                                        style.body_font = font.name
                                    if font.size:
                                        style.body_font_size = int(font.size.pt)
                                    if font.color and hasattr(font.color, 'rgb') and font.color.rgb:
                                        style.body_color = str(font.color.rgb)
                        break
                break
            
            # Set defaults if not found
            if not style.title_font:
                style.title_font = "Calibri"
            if not style.title_font_size:
                style.title_font_size = 44
            if not style.body_font:
                style.body_font = "Calibri"
            if not style.body_font_size:
                style.body_font_size = 18
                
        except Exception as e:
            print(f"Error extracting styles: {e}")
            # Return default style
            style = TemplateStyle(
                title_font="Calibri",
                title_font_size=44,
                body_font="Calibri",
                body_font_size=18
            )
        
        return style
    
    def _extract_layouts(self, prs: Presentation) -> List[TemplateLayout]:
        """Extract slide layout information"""
        
        layouts = []
        
        for i, layout in enumerate(prs.slide_layouts):
            placeholders = {}
            has_title = False
            has_content = False
            has_image = False
            
            try:
                for placeholder in layout.placeholders:
                    ph_type = placeholder.placeholder_format.type
                    ph_id = placeholder.placeholder_format.idx
                    
                    # Map placeholder types
                    if ph_type == 1:  # Title
                        placeholders[ph_id] = "title"
                        has_title = True
                    elif ph_type == 2:  # Content/Body
                        placeholders[ph_id] = "content"
                        has_content = True
                    elif ph_type in [8, 18]:  # Picture
                        placeholders[ph_id] = "picture"
                        has_image = True
                    else:
                        placeholders[ph_id] = "other"
                
                layout_info = TemplateLayout(
                    layout_name=layout.name if hasattr(layout, 'name') else f"Layout {i+1}",
                    layout_id=i,
                    placeholders=placeholders,
                    has_title=has_title,
                    has_content=has_content,
                    has_image=has_image
                )
                
                layouts.append(layout_info)
                
            except Exception as e:
                print(f"Error processing layout {i}: {e}")
                continue
        
        return layouts
    
    def _extract_images(self, file_bytes: bytes) -> List[Dict[str, Any]]:
        """Extract images from the template file"""
        
        images = []
        
        try:
            with zipfile.ZipFile(BytesIO(file_bytes), 'r') as zip_file:
                # Look for images in media folder
                for file_name in zip_file.namelist():
                    if file_name.startswith('ppt/media/') and any(
                        file_name.lower().endswith(ext) 
                        for ext in ['.png', '.jpg', '.jpeg', '.gif', '.bmp']
                    ):
                        try:
                            image_data = zip_file.read(file_name)
                            images.append({
                                'filename': os.path.basename(file_name),
                                'path': file_name,
                                'data': image_data,
                                'size': len(image_data)
                            })
                        except Exception as e:
                            print(f"Error reading image {file_name}: {e}")
                            continue
                            
        except Exception as e:
            print(f"Error extracting images: {e}")
        
        return images
    
    # ...existing code...

# ...existing code...

    def _extract_theme_colors(self, prs) -> Dict[str, str]:
        """Extract theme colors from presentation"""
        colors = {}
        
        def _safe_extract_fill_color(fill, color_key):
            """Safely extract color from a fill object"""
            try:
                # Check if fill has a type and is not NoFill
                if not hasattr(fill, 'type') or fill.type is None:
                    return None
                
                # Only try to extract color if fill has solid color
                if hasattr(fill, 'fore_color'):
                    fore_color = fill.fore_color
                    if hasattr(fore_color, 'rgb') and fore_color.rgb is not None:
                        return str(fore_color.rgb)
                        
            except Exception:
                pass
            return None
        
        try:
            # Try to extract colors from slide master shapes
            slide_master = prs.slide_master
            
            for shape in slide_master.shapes:
                try:
                    # Extract fill colors
                    if hasattr(shape, 'fill'):
                        color = _safe_extract_fill_color(shape.fill, f'master_fill_{len(colors)}')
                        if color and len(colors) < 6:
                            colors[f'master_fill_{len(colors)}'] = color
                    
                    # Extract text colors from text frames
                    if hasattr(shape, 'text_frame') and shape.text_frame is not None:
                        for paragraph in shape.text_frame.paragraphs:
                            for run in paragraph.runs:
                                try:
                                    font_color = run.font.color
                                    if hasattr(font_color, 'rgb') and font_color.rgb is not None:
                                        if len(colors) < 6:
                                            colors[f'text_{len(colors)}'] = str(font_color.rgb)
                                        break
                                except Exception:
                                    continue
                            if len(colors) >= 6:
                                break
                        if len(colors) >= 6:
                            break
                            
                except Exception:
                    continue
                    
        except Exception as e:
            print(f"Warning: Could not extract master colors: {e}")
        
        # Fallback: Extract colors from slide layouts
        if len(colors) < 4:
            try:
                # Safely get slide layouts count
                total_layouts = len(prs.slide_layouts)
                layouts_to_check = min(3, total_layouts)  # Check max 3 layouts
                
                for i in range(layouts_to_check):
                    try:
                        layout = prs.slide_layouts[i]
                        # Safely iterate through shapes
                        if hasattr(layout, 'shapes'):
                            for shape in layout.shapes:
                                try:
                                    if hasattr(shape, 'fill') and shape.fill is not None:
                                        color = _safe_extract_fill_color(shape.fill, f'layout_{i}_{len(colors)}')
                                        if color and len(colors) < 6:
                                            colors[f'layout_{i}_{len(colors)}'] = color
                                            
                                except Exception:
                                    continue
                                if len(colors) >= 6:
                                    break
                        if len(colors) >= 6:
                            break
                    except Exception:
                        continue
                        
            except Exception as e:
                print(f"Warning: Could not extract layout colors: {e}")
        
        # Final fallback: Extract from slides if template has any
        if len(colors) < 4:
            try:
                slide_count = len(prs.slides)
                if slide_count > 0:
                    # Only check first slide to avoid iteration errors
                    slide = prs.slides[0]
                    for shape in slide.shapes:
                        try:
                            if hasattr(shape, 'fill'):
                                color = _safe_extract_fill_color(shape.fill, f'slide_0_{len(colors)}')
                                if color and len(colors) < 6:
                                    colors[f'slide_0_{len(colors)}'] = color
                        except Exception:
                            continue
                        if len(colors) >= 6:
                            break
                            
            except Exception as e:
                print(f"Warning: Could not extract slide colors: {e}")
        
        # Ensure we have standard color names with meaningful defaults
        standard_colors = {
            'background1': 'FFFFFF',
            'text1': '000000', 
            'accent1': '4472C4',
            'accent2': '70AD47',
            'accent3': 'FFC000',
            'accent4': 'C5504B'
        }
        
        # Use extracted colors if available, otherwise use defaults
        final_colors = {}
        color_values = list(colors.values())
        
        for i, (name, default) in enumerate(standard_colors.items()):
            if i < len(color_values):
                final_colors[name] = color_values[i]
            else:
                final_colors[name] = default
        
        return final_colors

# ...existing code...
    
    def get_best_layout_for_slide(self, layouts: List[TemplateLayout], slide_type: str) -> TemplateLayout:
        """Select the most appropriate layout for a given slide type"""
        
        if slide_type == "title":
            # Look for title-only layout
            for layout in layouts:
                if layout.has_title and not layout.has_content:
                    return layout
            # Fallback to first layout with title
            for layout in layouts:
                if layout.has_title:
                    return layout
                    
        elif slide_type == "content":
            # Look for content layout with title
            for layout in layouts:
                if layout.has_title and layout.has_content:
                    return layout
                    
        elif slide_type == "conclusion":
            # Similar to title slide
            for layout in layouts:
                if layout.has_title and layout.has_content:
                    return layout
        
        # Fallback to first available layout
        return layouts[0] if layouts else None
    
    def validate_template(self, uploaded_file) -> bool:
        """Validate if the uploaded file is a valid PowerPoint template"""
        
        try:
            # Check file extension
            filename = uploaded_file.name.lower()
            if not any(filename.endswith(ext) for ext in self.supported_formats):
                return False
            
            # Try to load as presentation
            file_bytes = uploaded_file.getvalue()
            prs = Presentation(BytesIO(file_bytes))
            
            # Check if it has slide layouts
            if len(prs.slide_layouts) == 0:
                return False
                
            return True
            
        except Exception as e:
            print(f"Template validation error: {e}")
            return False