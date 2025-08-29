---
title: Text to PowerPoint Generator
emoji: 📊
colorFrom: blue
colorTo: purple
sdk: streamlit
sdk_version: "1.39.0"
app_file: app.py
pinned: false
license: mit
short_description: Transform text into professional presentations with AI
---

# Text to PowerPoint Generator

🎯 **Transform your text into professional presentations with AI-powered automation**

A web application that converts bulk text, markdown, or prose into fully formatted PowerPoint presentations using your custom templates and preferred AI provider.

## 🌟 Features

- **AI-Powered Content Generation**: Intelligently breaks down text into structured slide content
- **Template Style Preservation**: Maintains your brand consistency by applying uploaded template styling
- **Multiple AI Providers**: Support for OpenAI, Anthropic, and Google Gemini APIs
- **Smart Slide Organization**: Automatically determines optimal number of slides and content distribution
- **Image Reuse**: Incorporates images from your template where appropriate
- **Secure Processing**: API keys are never stored or logged

## 🚀 Demo

🔗 **[Live Demo](https://your-huggingface-space-url)**

## 📋 Requirements

- Python 3.9+
- Streamlit
- python-pptx
- API key from one of the supported providers:
  - OpenAI API Key
  - Anthropic API Key  
  - Google Gemini API Key

## 🛠️ Installation

### Local Development

1. **Clone the repository**
   ```bash
   git clone https://github.com/your-username/text-to-powerpoint-generator.git
   cd text-to-powerpoint-generator
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Run the application**
   ```bash
   streamlit run app.py
   ```

4. **Open your browser**
   Navigate to `http://localhost:8501`

### Docker Deployment

1. **Build the Docker image**
   ```bash
   docker build -t text-to-ppt-generator .
   ```

2. **Run the container**
   ```bash
   docker run -p 7860:7860 text-to-ppt-generator
   ```

### Hugging Face Spaces Deployment

This app is ready for deployment on Hugging Face Spaces with the following configuration:

- **SDK**: Streamlit 1.39.0
- **Python**: 3.9+
- **Port**: 7860
- **Hardware**: CPU (Basic)
2. Create a new Space on [Hugging Face Spaces](https://huggingface.co/spaces)
3. Connect your forked repository
4. The app will be automatically deployed

## 📖 Usage

### Step 1: Input Your Content
- Paste your text, markdown, or long-form prose into the text area
- The app supports various content formats and lengths

### Step 2: Configure AI Settings
- Choose your preferred AI provider (OpenAI, Anthropic, or Google Gemini)
- Enter your API key securely
- Optionally provide tone/style guidance (e.g., "investor pitch deck", "technical presentation")

### Step 3: Upload Template
- Upload a PowerPoint template file (.pptx or .potx)
- The app will analyze and extract styling information
- Maximum file size: 500MB

### Step 4: Generate Presentation
- Click "Generate Presentation" to start the process
- The AI will analyze your text and create structured slide content
- Template styling will be applied automatically

### Step 5: Download
- Download your generated presentation
- The file maintains all template styling and includes reused images

## 🏗️ Architecture

### Text Processing Pipeline

1. **Input Validation**: Validates text content and file uploads
2. **Template Analysis**: Extracts styling information from uploaded template
   - Colors, fonts, and theme elements
   - Slide layouts and placeholder structures
   - Images and media assets
3. **AI Processing**: Uses selected LLM to convert text into structured slides
   - Intelligent content segmentation
   - Title and bullet point generation
   - Slide type classification
4. **Presentation Generation**: Creates final PowerPoint file
   - Applies template styling
   - Incorporates template images
   - Generates downloadable .pptx file

### Style Application Process

The application preserves template styling through:

- **Font Matching**: Extracts and applies title and body font styles
- **Color Schemes**: Maintains template color themes and accent colors
- **Layout Preservation**: Uses template slide layouts and placeholder positions
- **Image Integration**: Reuses images from template in appropriate locations
- **Theme Consistency**: Applies background colors and design elements

## 🔧 Configuration

### Environment Variables

- `STREAMLIT_SERVER_PORT`: Server port (default: 7860)
- `STREAMLIT_SERVER_ADDRESS`: Server address (default: 0.0.0.0)

### API Key Security

- API keys are handled securely and never stored
- Keys are only used during the session for API calls
- No logging or persistence of sensitive information

## 📁 Project Structure

```
text-to-powerpoint-generator/
├── app.py                          # Main Streamlit application
├── src/
│   ├── __init__.py
│   ├── llm_handler.py              # LLM integration module
│   ├── template_analyzer.py        # PowerPoint template analysis
│   ├── presentation_generator.py   # Presentation creation logic
│   └── utils.py                    # Utility functions
├── requirements.txt                # Python dependencies
├── Dockerfile                      # Container configuration
├── index.html                      # Landing page
├── README.md                       # Documentation
└── LICENSE                         # MIT License
```

## 🤖 Supported AI Providers

### OpenAI
- **Model**: GPT-3.5-turbo or GPT-4
- **API Key Format**: `sk-...`
- **Features**: Excellent content structuring and natural language processing

### Anthropic
- **Model**: Claude-3-Sonnet
- **API Key Format**: `sk-ant-...`  
- **Features**: Strong reasoning and content organization

### Google Gemini
- **Model**: Gemini-Pro
- **API Key Format**: Various formats accepted
- **Features**: Multimodal capabilities and efficient processing

## 🎨 Customization

### Slide Generation Parameters

You can customize the presentation generation by:

- **Max Slides**: Adjust the maximum number of slides (5-20)
- **Tone Guidance**: Provide style instructions like:
  - "investor pitch deck"
  - "technical presentation"
  - "educational content"
  - "sales presentation"

### Template Compatibility

Works with various PowerPoint template types:
- Corporate templates
- Educational presentations
- Creative designs
- Technical documentation templates

## 🔍 Troubleshooting

### Common Issues

1. **Template Upload Fails**
   - Ensure file is .pptx or .potx format
   - Check file size is under 500MB
   - Verify template is not corrupted

2. **API Key Errors**
   - Verify API key format is correct
   - Check API key has sufficient credits/permissions
   - Ensure internet connectivity for API calls

3. **Generation Fails**
   - Try shorter text input
   - Check API provider status
   - Verify template has valid slide layouts

### Error Messages

The application provides detailed error messages for:
- Invalid file formats
- API connection issues
- Template parsing problems
- Content processing errors

## 📊 Limitations

- Maximum file size: 500MB for templates
- Text input limit: 50,000 characters
- API rate limits apply based on your provider
- Complex template layouts may not be perfectly preserved
- No AI image generation (only reuses template images)

## 🤝 Contributing

We welcome contributions! Please see our contributing guidelines:

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

### Development Setup

```bash
# Clone your fork
git clone https://github.com/your-username/text-to-powerpoint-generator.git

# Install development dependencies
pip install -r requirements.txt

# Run tests
python -m pytest tests/

# Run the app
streamlit run app.py
```

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- **python-pptx**: Core PowerPoint manipulation library
- **Streamlit**: Web application framework
- **OpenAI/Anthropic/Google**: AI providers powering the text processing
- **Hugging Face**: Hosting and deployment platform

## 📞 Support

- **Issues**: [GitHub Issues](https://github.com/your-username/text-to-powerpoint-generator/issues)
- **Discussions**: [GitHub Discussions](https://github.com/your-username/text-to-powerpoint-generator/discussions)
- **Documentation**: This README and inline code comments

## 🔄 Version History

- **v1.0.0** - Initial release with core functionality
- **v1.1.0** - Added multi-provider AI support
- **v1.2.0** - Enhanced template analysis and styling
- **v1.3.0** - Improved error handling and user experience

---

**Made with ❤️ using Python, Streamlit, and AI**

*Transform your ideas into presentations effortlessly!*