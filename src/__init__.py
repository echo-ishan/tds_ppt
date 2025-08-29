"""
Text to PowerPoint Generator

A web application that converts bulk text, markdown, or prose into fully 
formatted PowerPoint presentations using custom templates and AI providers.

Author: Your Name
License: MIT
Version: 1.0.0
"""

__version__ = "1.0.0"
__author__ = "Your Name"
__email__ = "your.email@example.com"
__license__ = "MIT"

# Import main classes for easier access
from .llm_handler import LLMHandler, SlideContent
from .template_analyzer import TemplateAnalyzer, TemplateInfo, TemplateStyle, TemplateLayout
from .presentation_generator import PresentationGenerator

__all__ = [
    'LLMHandler',
    'SlideContent', 
    'TemplateAnalyzer',
    'TemplateInfo',
    'TemplateStyle', 
    'TemplateLayout',
    'PresentationGenerator'
]