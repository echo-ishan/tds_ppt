import streamlit as st
import os
import tempfile
import zipfile
import warnings
from io import BytesIO
import json
from datetime import datetime

# Suppress urllib3 SSL warnings
warnings.filterwarnings('ignore', message='urllib3 v2 only supports OpenSSL 1.1.1+')

# Import our custom modules
from src.llm_handler import LLMHandler
from src.template_analyzer import TemplateAnalyzer
from src.presentation_generator import PresentationGenerator
from src.utils import validate_file_size, get_file_extension

# Page config
st.set_page_config(
    page_title="Text to PowerPoint Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        text-align: center;
        padding: 2rem 0;
        background: linear-gradient(90deg, #667eea 0%, #764ba2 100%);
        color: white;
        margin: -1rem -1rem 2rem -1rem;
        border-radius: 0 0 15px 15px;
    }
    
    .upload-section {
        background: #f8f9fa;
        padding: 20px;
        border-radius: 10px;
        margin: 10px 0;
    }
    
    .input-section {
        background: #e3f2fd;
        padding: 20px;
        border-radius: 10px;
        margin: 10px 0;
    }
    
    .api-section {
        background: #fff3e0;
        padding: 20px;
        border-radius: 10px;
        margin: 10px 0;
    }
    
    .stButton > button {
        background: linear-gradient(90deg, #667eea 0%, #764ba2 100%);
        color: white;
        border: none;
        border-radius: 25px;
        padding: 0.5rem 2rem;
        font-weight: bold;
    }
    
    .success-box {
        background: #d4edda;
        border: 1px solid #c3e6cb;
        border-radius: 5px;
        padding: 15px;
        color: #155724;
        margin: 10px 0;
    }
    
    .error-box {
        background: #f8d7da;
        border: 1px solid #f5c6cb;
        border-radius: 5px;
        padding: 15px;
        color: #721c24;
        margin: 10px 0;
    }
</style>
""", unsafe_allow_html=True)

def main():
    # Header
    st.markdown("""
    <div class="main-header">
        <h1>📊 Text to PowerPoint Generator</h1>
        <p>Transform your text into professional presentations with AI</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Initialize session state
    if 'generated_pptx' not in st.session_state:
        st.session_state.generated_pptx = None
    if 'processing' not in st.session_state:
        st.session_state.processing = False
    
    # Sidebar for configuration
    with st.sidebar:
        st.header("⚙️ Configuration")
        
        # LLM Provider Selection
        st.subheader("🤖 AI Provider")
        llm_provider = st.selectbox(
            "Choose your LLM provider:",
            ["OpenAI", "Anthropic", "Google Gemini"],
            help="Select which AI service you want to use"
        )
        
        # API Key Input
        api_key = st.text_input(
            f"Enter your {llm_provider} API Key:",
            type="password",
            help="Your API key is never stored or logged"
        )
        
        # Advanced Options
        st.subheader("🎯 Advanced Options")
        max_slides = st.slider("Maximum slides:", 5, 20, 10)
        tone_guidance = st.text_input(
            "Tone/Style guidance (optional):",
            placeholder="e.g., investor pitch deck, technical presentation"
        )
    
    # Main content area
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown('<div class="input-section">', unsafe_allow_html=True)
        st.subheader("📝 Input Text")
        
        input_text = st.text_area(
            "Paste your text, markdown, or prose:",
            height=300,
            placeholder="Enter the content you want to convert into a presentation...",
            help="Supports plain text, markdown, and long-form prose"
        )
        
        # Text statistics
        if input_text:
            word_count = len(input_text.split())
            char_count = len(input_text)
            st.info(f"📊 Words: {word_count} | Characters: {char_count}")
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with col2:
        st.markdown('<div class="upload-section">', unsafe_allow_html=True)
        st.subheader("📁 Upload Template")
        
        uploaded_template = st.file_uploader(
            "Upload PowerPoint template (.pptx or .potx):",
            type=['pptx', 'potx'],
            help="Upload a PowerPoint file to use as styling template"
        )
        
        if uploaded_template:
            file_size = len(uploaded_template.getvalue()) / (1024 * 1024)  # MB
            if file_size > 500:
                st.error("❌ File size exceeds 500MB limit")
            else:
                st.success(f"✅ Template uploaded: {uploaded_template.name} ({file_size:.1f}MB)")
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Generation section
    st.markdown('<div class="api-section">', unsafe_allow_html=True)
    st.subheader("🚀 Generate Presentation")
    
    # Validation
    can_generate = all([
        input_text and input_text.strip(),
        api_key and api_key.strip(),
        uploaded_template is not None
    ])
    
    if not can_generate:
        missing_items = []
        if not input_text or not input_text.strip():
            missing_items.append("Input text")
        if not api_key or not api_key.strip():
            missing_items.append("API key")
        if uploaded_template is None:
            missing_items.append("PowerPoint template")
        
        st.warning(f"⚠️ Please provide: {', '.join(missing_items)}")
    
    # Generate button
    col_gen1, col_gen2, col_gen3 = st.columns([1, 2, 1])
    with col_gen2:
        generate_btn = st.button(
            "🎯 Generate Presentation",
            disabled=not can_generate or st.session_state.processing,
            use_container_width=True
        )
    
    # Generation process
    if generate_btn and can_generate:
        st.session_state.processing = True
        
        try:
            with st.spinner("🔄 Generating your presentation..."):
                # Initialize handlers
                llm_handler = LLMHandler(llm_provider, api_key)
                template_analyzer = TemplateAnalyzer()
                presentation_generator = PresentationGenerator()
                
                # Step 1: Analyze template
                st.info("📊 Step 1: Analyzing template...")
                template_info = template_analyzer.analyze_template(uploaded_template)
                
                # Step 2: Process text with LLM
                st.info("🤖 Step 2: Processing text with AI...")
                slide_content = llm_handler.process_text_to_slides(
                    input_text, 
                    max_slides, 
                    tone_guidance
                )
                
                # Step 3: Generate presentation
                st.info("🎨 Step 3: Creating presentation...")
                pptx_bytes = presentation_generator.create_presentation(
                    slide_content, 
                    template_info, 
                    uploaded_template
                )
                
                # Store in session state
                st.session_state.generated_pptx = pptx_bytes
                st.session_state.processing = False
                
                st.success("✅ Presentation generated successfully!")
                
        except Exception as e:
            st.session_state.processing = False
            st.error(f"❌ Error generating presentation: {str(e)}")
            st.exception(e)
    
    # Download section
    if st.session_state.generated_pptx:
        st.markdown("---")
        st.subheader("📥 Download Your Presentation")
        
        col_dl1, col_dl2, col_dl3 = st.columns([1, 2, 1])
        with col_dl2:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"generated_presentation_{timestamp}.pptx"
            
            st.download_button(
                label="📥 Download PowerPoint",
                data=st.session_state.generated_pptx,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True
            )
    
    st.markdown('</div>', unsafe_allow_html=True)
    
    # Footer
    st.markdown("---")
    st.markdown("""
    <div style="text-align: center; color: #666; padding: 20px;">
        <p>🔒 Your API keys and data are never stored or logged</p>
        <p>Made with ❤️ using Streamlit and Python</p>
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()