import os
import tempfile
import zipfile
from typing import Optional, Tuple
import mimetypes

def validate_file_size(file_data: bytes, max_size_mb: int = 500) -> Tuple[bool, str]:
    """
    Validate file size against maximum limit
    
    Args:
        file_data: File data in bytes
        max_size_mb: Maximum allowed size in MB
    
    Returns:
        Tuple of (is_valid, error_message)
    """
    file_size_mb = len(file_data) / (1024 * 1024)
    
    if file_size_mb > max_size_mb:
        return False, f"File size ({file_size_mb:.1f}MB) exceeds maximum limit of {max_size_mb}MB"
    
    return True, ""

def get_file_extension(filename: str) -> str:
    """
    Get file extension from filename
    
    Args:
        filename: Name of the file
    
    Returns:
        File extension (including dot)
    """
    return os.path.splitext(filename)[1].lower()

def is_powerpoint_file(filename: str) -> bool:
    """
    Check if file is a PowerPoint file based on extension
    
    Args:
        filename: Name of the file
    
    Returns:
        True if file is PowerPoint format
    """
    valid_extensions = ['.pptx', '.potx', '.ppt', '.pot']
    return get_file_extension(filename) in valid_extensions

def validate_text_input(text: str, min_length: int = 10, max_length: int = 50000) -> Tuple[bool, str]:
    """
    Validate text input length and content
    
    Args:
        text: Input text to validate
        min_length: Minimum required length
        max_length: Maximum allowed length
    
    Returns:
        Tuple of (is_valid, error_message)
    """
    if not text or not text.strip():
        return False, "Text input cannot be empty"
    
    text_length = len(text.strip())
    
    if text_length < min_length:
        return False, f"Text is too short (minimum {min_length} characters required)"
    
    if text_length > max_length:
        return False, f"Text is too long (maximum {max_length} characters allowed)"
    
    return True, ""

def create_safe_filename(text: str, extension: str = ".pptx") -> str:
    """
    Create a safe filename from text input
    
    Args:
        text: Base text for filename
        extension: File extension to append
    
    Returns:
        Safe filename string
    """
    # Take first few words and clean them
    words = text.split()[:3]
    base_name = "_".join(words)
    
    # Remove unsafe characters
    safe_chars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-"
    safe_name = "".join(c for c in base_name if c in safe_chars)
    
    # Ensure it's not empty and not too long
    if not safe_name:
        safe_name = "presentation"
    elif len(safe_name) > 50:
        safe_name = safe_name[:50]
    
    return f"{safe_name}{extension}"

def count_words_and_chars(text: str) -> Tuple[int, int]:
    """
    Count words and characters in text
    
    Args:
        text: Input text
    
    Returns:
        Tuple of (word_count, character_count)
    """
    if not text:
        return 0, 0
    
    words = len(text.split())
    chars = len(text)
    
    return words, chars

def estimate_slide_count(text: str, words_per_slide: int = 50) -> int:
    """
    Estimate appropriate number of slides based on text length
    
    Args:
        text: Input text
        words_per_slide: Average words per slide
    
    Returns:
        Estimated slide count
    """
    if not text:
        return 1
    
    word_count = len(text.split())
    estimated_slides = max(1, round(word_count / words_per_slide))
    
    # Cap at reasonable limits
    return min(max(estimated_slides, 3), 15)

def truncate_text(text: str, max_length: int = 100) -> str:
    """
    Truncate text to specified length with ellipsis
    
    Args:
        text: Text to truncate
        max_length: Maximum length before truncation
    
    Returns:
        Truncated text
    """
    if len(text) <= max_length:
        return text
    
    return text[:max_length-3] + "..."

def format_file_size(size_bytes: int) -> str:
    """
    Format file size in human readable format
    
    Args:
        size_bytes: Size in bytes
    
    Returns:
        Formatted size string
    """
    if size_bytes == 0:
        return "0B"
    
    size_names = ["B", "KB", "MB", "GB"]
    i = 0
    
    while size_bytes >= 1024 and i < len(size_names) - 1:
        size_bytes /= 1024.0
        i += 1
    
    return f"{size_bytes:.1f}{size_names[i]}"

def validate_api_key_format(api_key: str, provider: str) -> Tuple[bool, str]:
    """
    Basic validation of API key format (not actual key validation)
    
    Args:
        api_key: API key to validate
        provider: LLM provider name
    
    Returns:
        Tuple of (is_valid, error_message)
    """
    if not api_key or not api_key.strip():
        return False, "API key cannot be empty"
    
    api_key = api_key.strip()
    
    # Basic format checks
    if provider.lower() == "openai":
        if not api_key.startswith("sk-") or len(api_key) < 20:
            return False, "OpenAI API key should start with 'sk-' and be at least 20 characters"
    elif provider.lower() == "anthropic":
        if not api_key.startswith("sk-ant-") or len(api_key) < 20:
            return False, "Anthropic API key should start with 'sk-ant-' and be at least 20 characters"
    elif provider.lower() == "google gemini":
        if len(api_key) < 20:
            return False, "Google Gemini API key should be at least 20 characters"
    
    return True, ""

def sanitize_slide_title(title: str) -> str:
    """
    Sanitize slide title to remove problematic characters
    
    Args:
        title: Raw slide title
    
    Returns:
        Sanitized title
    """
    if not title:
        return "Untitled Slide"
    
    # Remove newlines and excessive whitespace
    sanitized = " ".join(title.split())
    
    # Limit length
    if len(sanitized) > 100:
        sanitized = sanitized[:97] + "..."
    
    return sanitized

def sanitize_slide_content(content: str) -> str:
    """
    Sanitize slide content to ensure it's suitable for presentation
    
    Args:
        content: Raw slide content
    
    Returns:
        Sanitized content
    """
    if not content:
        return "Content point"
    
    # Remove excessive whitespace and newlines
    sanitized = " ".join(content.split())
    
    # Limit length for readability
    if len(sanitized) > 200:
        sanitized = sanitized[:197] + "..."
    
    return sanitized

def extract_key_phrases(text: str, max_phrases: int = 10) -> list:
    """
    Extract key phrases from text for better slide organization
    
    Args:
        text: Input text
        max_phrases: Maximum number of phrases to extract
    
    Returns:
        List of key phrases
    """
    if not text:
        return []
    
    # Simple keyword extraction based on sentence structure
    sentences = text.split('.')
    key_phrases = []
    
    for sentence in sentences[:max_phrases]:
        sentence = sentence.strip()
        if len(sentence) > 10:  # Skip very short fragments
            # Take first part of sentence as key phrase
            words = sentence.split()[:8]  # Limit to 8 words
            phrase = " ".join(words)
            if phrase and phrase not in key_phrases:
                key_phrases.append(phrase)
    
    return key_phrases[:max_phrases]

def clean_temp_directory():
    """
    Clean up temporary files created during processing
    """
    try:
        temp_dir = tempfile.gettempdir()
        for filename in os.listdir(temp_dir):
            if filename.startswith('pptx_gen_') or filename.startswith('tmp'):
                try:
                    file_path = os.path.join(temp_dir, filename)
                    if os.path.isfile(file_path):
                        os.unlink(file_path)
                except Exception:
                    pass  # Ignore errors during cleanup
    except Exception:
        pass  # Ignore errors during cleanup

def log_processing_stats(text_length: int, slide_count: int, processing_time: float, provider: str):
    """
    Log processing statistics (for debugging/monitoring)
    
    Args:
        text_length: Length of input text
        slide_count: Number of slides generated
        processing_time: Time taken to process
        provider: LLM provider used
    """
    print(f"Processing Stats:")
    print(f"  Text length: {text_length} characters")
    print(f"  Slides generated: {slide_count}")
    print(f"  Processing time: {processing_time:.2f} seconds")
    print(f"  LLM provider: {provider}")
    print(f"  Avg time per slide: {processing_time/slide_count:.2f} seconds")

# Error messages
ERROR_MESSAGES = {
    'file_too_large': 'File size exceeds the maximum limit of 500MB',
    'invalid_file_type': 'Please upload a valid PowerPoint file (.pptx or .potx)',
    'empty_text': 'Please provide text content to convert',
    'invalid_api_key': 'Please provide a valid API key',
    'processing_failed': 'Failed to process your request. Please try again.',
    'template_invalid': 'The uploaded template file appears to be corrupted or invalid',
    'llm_error': 'Error communicating with the AI service. Please check your API key.',
}

# Success messages
SUCCESS_MESSAGES = {
    'file_uploaded': 'Template file uploaded successfully',
    'processing_started': 'Processing your presentation...',
    'slides_generated': 'Slides generated successfully',
    'presentation_ready': 'Your presentation is ready for download',
}