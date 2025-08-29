import openai
import anthropic
import google.generativeai as genai
import json
import re
from typing import List, Dict, Any
from dataclasses import dataclass

@dataclass
class SlideContent:
    title: str
    content: List[str]
    slide_type: str = "content"  # content, title, conclusion
    notes: str = ""

class LLMHandler:
    def __init__(self, provider: str, api_key: str):
        self.provider = provider.lower()
        self.api_key = api_key
        self._setup_client()
    
    def _setup_client(self):
        """Initialize the appropriate LLM client"""
        if self.provider == "openai":
            # Use modern OpenAI client
            from openai import OpenAI
            self.client = OpenAI(api_key=self.api_key)
        elif self.provider == "anthropic":
            self.client = anthropic.Anthropic(api_key=self.api_key)
        elif self.provider == "google gemini":
            genai.configure(api_key=self.api_key)
            # Use current Gemini 2.5 Flash model (not deprecated)
            self.client = genai.GenerativeModel('gemini-2.5-flash')
        else:
            raise ValueError(f"Unsupported LLM provider: {self.provider}")
    
    def process_text_to_slides(self, text: str, max_slides: int, tone_guidance: str = "") -> List[SlideContent]:
        """Convert input text to structured slide content using LLM"""
        
        # Create the prompt
        prompt = self._create_slide_prompt(text, max_slides, tone_guidance)
        
        # Get LLM response
        if self.provider == "openai":
            response = self._call_openai(prompt)
        elif self.provider == "anthropic":
            response = self._call_anthropic(prompt)
        elif self.provider == "google gemini":
            response = self._call_gemini(prompt)
        
        # Parse the response into structured slides
        slides = self._parse_llm_response(response)
        
        return slides
    
    def _create_slide_prompt(self, text: str, max_slides: int, tone_guidance: str) -> str:
        """Create a comprehensive prompt for slide generation"""
        
        base_prompt = f"""
Convert the following text into a structured PowerPoint presentation with {max_slides} or fewer slides.

INPUT TEXT:
{text}

TONE/STYLE GUIDANCE: {tone_guidance if tone_guidance else "Professional and clear"}

INSTRUCTIONS:
1. Create a logical flow starting with title slide, then key highlights, detailed findings, and conclusion
2. Extract and preserve all specific financial metrics, percentages, and dollar amounts EXACTLY as written
3. Include important quotes from executives or key stakeholders
4. Each content slide should have 3-5 concise bullet points (maximum 140 characters each)
5. Use professional business presentation language with complete sentences
6. Ensure numerical data is accurate and prominently featured
7. Structure should flow: Title → Executive Summary → Key Metrics → Detailed Analysis → Strategic Outlook → Conclusion
8. Avoid truncation indicators (...) and ensure all content is complete and readable
9. Use proper contact information (e.g., @alphabet.com instead of placeholder emails)

KEY CONTENT TO PRIORITIZE:
- Financial performance metrics (revenue, profit, growth rates)
- Year-over-year comparisons with specific percentages
- Segment performance breakdowns
- Executive commentary and strategic insights
- Forward-looking statements and guidance

OUTPUT FORMAT (JSON):
{{
  "slides": [
    {{
      "title": "Clear, descriptive slide title (max 60 characters)",
      "content": ["Specific bullet point with exact numbers", "Key insight or metric", "Strategic point or quote"],
      "slide_type": "title|content|conclusion",
      "notes": "Optional speaker notes with additional context"
    }}
  ]
}}

Focus on accuracy of financial data and create a professional investment-grade presentation. Generate the JSON response now:
"""
        
        return base_prompt
    
    def _call_openai(self, prompt: str) -> str:
        """Call OpenAI API"""
        try:
            response = self.client.chat.completions.create(
                model="gpt-4.1-mini",  # Updated to current model
                messages=[
                    {"role": "system", "content": "You are a presentation expert who creates structured, engaging slide content."},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=2000,
                temperature=0.3
            )
            return response.choices[0].message.content
        except Exception as e:
            raise Exception(f"OpenAI API error: {str(e)}")
    
    def _call_anthropic(self, prompt: str) -> str:
        """Call Anthropic API"""
        try:
            message = self.client.messages.create(
                model="claude-3-7-sonnet-20250219",  # Updated to current non-deprecated model
                max_tokens=2000,
                temperature=0.3,
                system="You are a presentation expert who creates structured, engaging slide content.",
                messages=[
                    {"role": "user", "content": prompt}
                ]
            )
            return message.content[0].text
        except Exception as e:
            raise Exception(f"Anthropic API error: {str(e)}")
    
    def _call_gemini(self, prompt: str) -> str:
        """Call Google Gemini API"""
        try:
            response = self.client.generate_content(prompt)
            return response.text
        except Exception as e:
            raise Exception(f"Google Gemini API error: {str(e)}")
    
    def _parse_llm_response(self, response: str) -> List[SlideContent]:
        """Parse LLM response into SlideContent objects"""
        try:
            # Try to extract JSON from response
            json_match = re.search(r'\{.*\}', response, re.DOTALL)
            if json_match:
                json_str = json_match.group()
                data = json.loads(json_str)
            else:
                # If no JSON found, try parsing the entire response
                data = json.loads(response)
            
            slides = []
            for slide_data in data.get("slides", []):
                # Ensure content is preserved properly
                content = slide_data.get("content", [])
                if isinstance(content, str):
                    # If content is a single string, split into bullet points
                    content = [line.strip() for line in content.split('\n') if line.strip()]
                
                slide = SlideContent(
                    title=slide_data.get("title", "Untitled Slide"),
                    content=content,
                    slide_type=slide_data.get("slide_type", "content"),
                    notes=slide_data.get("notes", "")
                )
                slides.append(slide)
            
            return slides
            
        except (json.JSONDecodeError, KeyError) as e:
            print(f"JSON parsing failed: {e}")
            # Fallback: Parse text manually
            return self._fallback_parse(response)
    
    def _fallback_parse(self, response: str) -> List[SlideContent]:
        """Fallback parser when JSON parsing fails"""
        slides = []
        
        # Split by common slide indicators
        slide_sections = re.split(r'(?i)slide\s*\d+|#{1,2}\s*', response)
        
        for i, section in enumerate(slide_sections):
            if not section.strip():
                continue
                
            lines = [line.strip() for line in section.strip().split('\n') if line.strip()]
            if not lines:
                continue
            
            # First line is usually the title
            title = lines[0] if lines else f"Slide {i+1}"
            
            # Rest are content points
            content = []
            for line in lines[1:]:
                # Remove markdown bullets and clean up
                cleaned = re.sub(r'^[\-\*\+•]\s*', '', line)
                if cleaned and len(cleaned) > 5:  # Avoid very short fragments
                    content.append(cleaned)
            
            if not content:
                content = ["Key points to be added"]
            
            slides.append(SlideContent(
                title=title,
                content=content[:6],  # Limit to 6 points max
                slide_type="content"
            ))
        
        # Ensure we have at least one slide
        if not slides:
            slides.append(SlideContent(
                title="Generated Presentation",
                content=["Content extracted from your text"],
                slide_type="title"
            ))
        
        return slides

    def validate_api_key(self) -> bool:
        """Validate if the API key is working"""
        try:
            test_prompt = "Hello, this is a test."
            
            if self.provider == "openai":
                response = self.client.chat.completions.create(
                    model="gpt-4.1-mini",  # Updated to current model
                    messages=[{"role": "user", "content": test_prompt}],
                    max_tokens=10
                )
                return True
            elif self.provider == "anthropic":
                message = self.client.messages.create(
                    model="claude-3-7-sonnet-20250219",  # Updated to current non-deprecated model
                    max_tokens=10,
                    messages=[{"role": "user", "content": test_prompt}]
                )
                return True
            elif self.provider == "google gemini":
                model = genai.GenerativeModel('gemini-2.5-flash')
                response = model.generate_content(test_prompt)
                return True
                
        except Exception:
            return False
        
        return False