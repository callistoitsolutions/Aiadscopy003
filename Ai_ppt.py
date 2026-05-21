import streamlit as st
import requests
import base64
import io
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from PIL import Image
import time
import json
import pandas as pd
import zipfile
import matplotlib.pyplot as plt
from io import BytesIO
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from datetime import datetime
import hashlib

# ============================================================================
# PAGE CONFIGURATION
# ============================================================================

st.set_page_config(
    page_title="AI PowerPoint Generator Pro",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ============================================================================
# TEMPLATE MANAGEMENT FUNCTIONS
# ============================================================================

def generate_template_id():
    """Generate unique template ID"""
    return hashlib.md5(str(datetime.now().timestamp()).encode()).hexdigest()[:8]

def save_template_to_state(name, template_data):
    """Save template to session state"""
    template_id = generate_template_id()
    template_data['id'] = template_id
    template_data['name'] = name
    template_data['created_at'] = datetime.now().strftime("%Y-%m-%d %H:%M")
    template_data['usage_count'] = 0
    st.session_state.templates[template_id] = template_data
    return template_id

def load_template_from_state(template_id):
    """Load template from session state"""
    return st.session_state.templates.get(template_id, None)

def delete_template(template_id):
    """Delete template from session state"""
    if template_id in st.session_state.templates:
        del st.session_state.templates[template_id]
        return True
    return False

def export_all_templates():
    """Export all templates as JSON"""
    return json.dumps(st.session_state.templates, indent=2)

def import_templates(json_data):
    """Import templates from JSON"""
    try:
        templates = json.loads(json_data)
        st.session_state.templates.update(templates)
        return True
    except:
        return False

def get_preset_templates():
    """Get preset professional templates"""
    return {
        "pitch_deck": {
            "name": "🚀 Startup Pitch Deck",
            "category": "Pitch",
            "slide_count": 10,
            "tone": "Persuasive",
            "audience": "Investors",
            "theme": "Gradient Modern",
            "image_mode": "With Images",
            "language": "English",
            "description": "Perfect for startup pitches with 10-slide structure"
        },
        "corporate_report": {
            "name": "📈 Corporate Report",
            "category": "Business",
            "slide_count": 12,
            "tone": "Formal",
            "audience": "Corporate",
            "theme": "Corporate Blue",
            "image_mode": "With Images",
            "language": "English",
            "description": "Professional business reporting format"
        },
        "training_session": {
            "name": "🎓 Training Session",
            "category": "Training",
            "slide_count": 15,
            "tone": "Educational",
            "audience": "Students",
            "theme": "Pastel Soft",
            "image_mode": "With Images",
            "language": "English",
            "description": "Educational content with clear structure"
        },
        "sales_pitch": {
            "name": "💼 Sales Pitch",
            "category": "Sales",
            "slide_count": 8,
            "tone": "Persuasive",
            "audience": "Clients",
            "theme": "Professional Green",
            "image_mode": "With Images",
            "language": "English",
            "description": "Compelling sales presentation format"
        },
        "tech_overview": {
            "name": "🔧 Technical Overview",
            "category": "Technical",
            "slide_count": 10,
            "tone": "Neutral",
            "audience": "Managers",
            "theme": "Minimal Dark",
            "image_mode": "With Images",
            "language": "English",
            "description": "Technical documentation and overview"
        },
        "marketing_campaign": {
            "name": "📣 Marketing Campaign",
            "category": "Marketing",
            "slide_count": 9,
            "tone": "Inspirational",
            "audience": "Corporate",
            "theme": "Elegant Purple",
            "image_mode": "With Images",
            "language": "English",
            "description": "Creative marketing strategy presentation"
        }
    }

# ============================================================================
# IMAGE GENERATION FUNCTIONS
# ============================================================================

def generate_topic_search_terms(main_topic, slide_title, image_prompt):
    """Generate search terms prioritizing topic relevance"""
    search_terms = []
    
    if image_prompt and image_prompt.strip():
        search_terms.append(image_prompt.strip())
    
    if main_topic and slide_title:
        search_terms.append(f"{main_topic} {slide_title}")
    
    if slide_title:
        search_terms.append(slide_title)
    
    if main_topic:
        search_terms.append(main_topic)
    
    seen = set()
    unique = []
    for term in search_terms:
        lower = term.lower().strip()
        if lower and lower not in seen:
            seen.add(lower)
            unique.append(term)
    
    return unique

def get_google_image(query, api_key, cx):
    """Get image using Google Custom Search API"""
    try:
        st.session_state.google_searches_used += 1
        
        url = "https://www.googleapis.com/customsearch/v1"
        
        params = {
            'key': api_key,
            'cx': cx,
            'q': query,
            'searchType': 'image',
            'num': 3,
            'imgSize': 'large',
            'imgType': 'photo',
            'safe': 'active',
            'fileType': 'jpg,png'
        }
        
        response = requests.get(url, params=params, timeout=10)
        
        if response.status_code == 200:
            data = response.json()
            
            if 'items' in data and len(data['items']) > 0:
                for item in data['items'][:3]:
                    try:
                        image_url = item['link']
                        img_response = requests.get(image_url, timeout=10, headers={
                            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
                        })
                        
                        if img_response.status_code == 200 and len(img_response.content) > 5000:
                            img = Image.open(io.BytesIO(img_response.content))
                            if img.size[0] > 300 and img.size[1] > 200:
                                return img_response.content
                    except:
                        continue
        
        return None
    except Exception as e:
        return None

def get_unsplash_image(query, width=800, height=600):
    """Get image from Unsplash Direct (Free)"""
    try:
        clean_query = query.strip().replace(' ', ',')
        url = f"https://source.unsplash.com/{width}x{height}/?{clean_query}"
        
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        }
        
        response = requests.get(url, timeout=15, allow_redirects=True, headers=headers)
        
        if response.status_code == 200 and len(response.content) > 5000:
            try:
                img = Image.open(io.BytesIO(response.content))
                if img.size[0] > 400 and img.size[1] > 300:
                    return response.content
            except:
                pass
        return None
    except:
        return None

def get_pexels_image(query, api_key):
    """Get image from Pexels Direct API"""
    if not api_key:
        return None
    
    try:
        url = "https://api.pexels.com/v1/search"
        headers = {"Authorization": api_key}
        params = {
            "query": query,
            "per_page": 3,
            "orientation": "landscape"
        }
        
        response = requests.get(url, headers=headers, params=params, timeout=10)
        
        if response.status_code == 200:
            data = response.json()
            if data.get("photos"):
                photo = data["photos"][0]
                img_url = photo["src"]["large"]
                
                img_response = requests.get(img_url, timeout=10)
                if img_response.status_code == 200:
                    return img_response.content
        return None
    except:
        return None

def get_topic_relevant_image(main_topic, slide_title, image_prompt, google_api_key, google_cx, use_unsplash, use_pexels, pexels_key):
    """Get highly relevant image using Google + fallbacks"""
    
    search_terms = generate_topic_search_terms(main_topic, slide_title, image_prompt)
    
    for i, term in enumerate(search_terms, 1):
        if google_api_key and google_cx:
            image_data = get_google_image(term, google_api_key, google_cx)
            if image_data:
                return image_data
        
        if use_pexels and pexels_key:
            image_data = get_pexels_image(term, pexels_key)
            if image_data:
                return image_data
        
        if use_unsplash:
            image_data = get_unsplash_image(term)
            if image_data:
                return image_data
    
    fallback = main_topic.split()[0] if main_topic else "business"
    
    if google_api_key and google_cx:
        image_data = get_google_image(fallback, google_api_key, google_cx)
        if image_data:
            return image_data
    
    if use_unsplash:
        image_data = get_unsplash_image(fallback)
        if image_data:
            return image_data
    
    return None

# ============================================================================
# AI CONTENT GENERATION
# ============================================================================

def repair_truncated_json(json_text):
    """Attempt to repair truncated JSON from AI response"""
    text = json_text.strip()
    
    if text.startswith("```json"):
        text = text[7:]
    if text.startswith("```"):
        text = text[3:]
    if text.endswith("```"):
        text = text[:-3]
    text = text.strip()
    
    try:
        data = json.loads(text)
        return data
    except json.JSONDecodeError:
        pass
    
    slides = []
    slides_start = text.find('"slides"')
    if slides_start == -1:
        return None
    
    bracket_pos = text.find('[', slides_start)
    if bracket_pos == -1:
        return None
    
    current_pos = bracket_pos + 1
    brace_count = 0
    slide_start = -1
    
    while current_pos < len(text):
        char = text[current_pos]
        
        if char == '{' and brace_count == 0:
            slide_start = current_pos
            brace_count = 1
        elif char == '{':
            brace_count += 1
        elif char == '}':
            brace_count -= 1
            if brace_count == 0 and slide_start != -1:
                slide_text = text[slide_start:current_pos + 1]
                try:
                    slide_obj = json.loads(slide_text)
                    if 'title' in slide_obj:
                        if 'bullets' not in slide_obj:
                            slide_obj['bullets'] = []
                        if 'image_prompt' not in slide_obj:
                            slide_obj['image_prompt'] = slide_obj['title']
                        if 'speaker_notes' not in slide_obj:
                            slide_obj['speaker_notes'] = ""
                        slides.append(slide_obj)
                except:
                    pass
                slide_start = -1
        
        current_pos += 1
    
    if slides:
        return {"slides": slides}
    
    return None

def generate_content_with_claude(api_key, topic, category, slide_count, tone, audience, key_points, model_choice, language, grok_api_key=None, groq_api_key=None):
    """Generate presentation content using AI"""
    try:
        use_grok_api = "Grok" in model_choice and grok_api_key
        use_groq_api = "Groq" in model_choice and groq_api_key
        
        if use_groq_api:
            if "Llama 3.3" in model_choice:
                model = "llama-3.3-70b-versatile"
            else:
                model = "mixtral-8x7b-32768"
            api_url = "https://api.groq.com/openai/v1/chat/completions"
            headers = {
                "Authorization": f"Bearer {groq_api_key.strip()}",
                "Content-Type": "application/json",
            }
        elif use_grok_api:
            if "Grok-4" in model_choice:
                model = "grok-4-latest"
            elif "Grok-3" in model_choice:
                model = "grok-3-latest"
            else:
                model = "grok-2-latest"
            api_url = "https://api.x.ai/v1/chat/completions"
            headers = {
                "Authorization": f"Bearer {grok_api_key.strip()}",
                "Content-Type": "application/json",
            }
        else:
            if "Gemini" in model_choice:
                model = "google/gemini-2.0-flash-exp:free"
            elif "Llama" in model_choice:
                model = "meta-llama/llama-3.2-3b-instruct:free"
            elif "Mistral" in model_choice:
                model = "mistralai/mistral-7b-instruct:free"
            else:
                model = "anthropic/claude-3.5-sonnet"
            api_url = "https://openrouter.ai/api/v1/chat/completions"
            headers = {
                "Authorization": f"Bearer {api_key.strip()}",
                "Content-Type": "application/json",
            }
        
        calculated_tokens = min(slide_count * 350 + 500, 4000)
        language_instruction = f"Generate ALL content in {language} language." if language != "English" else ""
        
        prompt = f"""{language_instruction}
Create a {slide_count}-slide presentation about: {topic}

Category: {category} | Tone: {tone} | Audience: {audience}
{f"Include these points: {key_points}" if key_points else ""}

Return ONLY valid JSON (no markdown, no extra text):
{{"slides": [
  {{
    "title": "Main Title of Presentation",
    "bullets": [],
    "image_prompt": "professional {topic} banner",
    "speaker_notes": "Welcome and introduction"
  }},
  {{
    "title": "Key Point Title",
    "bullets": ["First important point about the topic", "Second key insight or fact", "Third supporting detail", "Fourth actionable item"],
    "image_prompt": "{topic} concept",
    "speaker_notes": "Explain these points in detail"
  }}
]}}

CRITICAL REQUIREMENTS:
1. First slide is TITLE ONLY (empty bullets array)
2. ALL OTHER SLIDES MUST have 3-5 bullet points
3. Each bullet must be a complete, informative sentence (8-15 words)
4. Total: exactly {slide_count} slides
5. Return ONLY the JSON object

Generate {slide_count} slides now:"""

        response = requests.post(
            api_url,
            headers=headers,
            json={
                "model": model,
                "max_tokens": calculated_tokens,
                "messages": [{"role": "user", "content": prompt}]
            },
            timeout=60
        )
        
        if response.status_code == 200:
            data = response.json()
            content_text = data["choices"][0]["message"]["content"]
            slides_data = repair_truncated_json(content_text)
            
            if slides_data and "slides" in slides_data:
                slides = slides_data["slides"]
                
                if not slides:
                    return None
                
                for i, slide in enumerate(slides):
                    if 'bullets' not in slide:
                        slide['bullets'] = []
                    if 'image_prompt' not in slide:
                        slide['image_prompt'] = slide.get('title', topic)
                    if 'speaker_notes' not in slide:
                        slide['speaker_notes'] = ""
                
                return slides
        return None
    except Exception as e:
        st.error(f"Error: {str(e)}")
        return None

def generate_content_with_retry(api_key, topic, category, slide_count, tone, audience, key_points, model_choice, language, grok_api_key=None, groq_api_key=None, max_retries=3):
    """Generate content with automatic retry"""
    for attempt in range(max_retries):
        try:
            result = generate_content_with_claude(api_key, topic, category, slide_count, tone, audience, key_points, model_choice, language, grok_api_key, groq_api_key)
            if result:
                return result
        except Exception as e:
            if "Rate limit" in str(e):
                if attempt < max_retries - 1:
                    wait_time = (attempt + 1) * 5
                    st.warning(f"⏳ Retrying in {wait_time}s...")
                    time.sleep(wait_time)
    return None

# ============================================================================
# ANALYSIS FUNCTIONS
# ============================================================================

def analyze_presentation(slides_content):
    """Analyze presentation quality"""
    issues = []
    suggestions = []
    score = 100
    
    for i, slide in enumerate(slides_content, 1):
        bullet_count = len(slide.get('bullets', []))
        if bullet_count > 5:
            issues.append(f"Slide {i}: Too many bullets ({bullet_count})")
            suggestions.append(f"Slide {i}: Reduce to 3-5 key points")
            score -= 5
        
        title_len = len(slide['title'])
        if title_len > 60:
            issues.append(f"Slide {i}: Title too long ({title_len} chars)")
            suggestions.append(f"Slide {i}: Shorten title to <60 characters")
            score -= 3
    
    score = max(0, score)
    return issues, suggestions, score

# ============================================================================
# EXPORT FUNCTIONS
# ============================================================================

def export_to_pdf(slides_content, topic):
    """Export to PDF"""
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    styles = getSampleStyleSheet()
    story = []
    
    title = Paragraph(f"<b>{topic}</b>", styles['Title'])
    story.append(title)
    story.append(Spacer(1, 12))
    
    for i, slide in enumerate(slides_content, 1):
        slide_title = Paragraph(f"<b>Slide {i}: {slide['title']}</b>", styles['Heading2'])
        story.append(slide_title)
        story.append(Spacer(1, 6))
        
        for bullet in slide.get('bullets', []):
            bullet_text = Paragraph(f"• {bullet}", styles['BodyText'])
            story.append(bullet_text)
        
        story.append(Spacer(1, 20))
    
    doc.build(story)
    buffer.seek(0)
    return buffer

def export_to_google_slides_json(slides_content, topic, theme):
    """Export to Google Slides JSON"""
    google_slides_data = {
        "title": topic,
        "theme": theme,
        "slides": []
    }
    
    for slide in slides_content:
        google_slide = {
            "title": slide['title'],
            "content": slide.get('bullets', []),
            "notes": slide.get('speaker_notes', ''),
            "imagePrompt": slide.get('image_prompt', '')
        }
        google_slides_data['slides'].append(google_slide)
    
    return json.dumps(google_slides_data, indent=2)

# ============================================================================
# POWERPOINT CREATION
# ============================================================================

def create_powerpoint(slides_content, theme, image_mode, google_api_key, google_cx, use_unsplash, use_pexels, pexels_key, category, audience, topic, image_position, logo_data, show_progress=True):
    """Create PowerPoint presentation"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    themes = {
        "Corporate Blue": {"bg": RGBColor(240, 248, 255), "accent": RGBColor(31, 119, 180), "text": RGBColor(0, 0, 0)},
        "Gradient Modern": {"bg": RGBColor(240, 242, 246), "accent": RGBColor(138, 43, 226), "text": RGBColor(0, 0, 0)},
        "Minimal Dark": {"bg": RGBColor(30, 30, 30), "accent": RGBColor(255, 215, 0), "text": RGBColor(255, 255, 255)},
        "Pastel Soft": {"bg": RGBColor(255, 250, 240), "accent": RGBColor(255, 182, 193), "text": RGBColor(60, 60, 60)},
        "Professional Green": {"bg": RGBColor(245, 255, 250), "accent": RGBColor(34, 139, 34), "text": RGBColor(0, 0, 0)},
        "Elegant Purple": {"bg": RGBColor(250, 245, 255), "accent": RGBColor(128, 0, 128), "text": RGBColor(0, 0, 0)}
    }
    
    color_scheme = themes.get(theme, themes["Corporate Blue"])
    
    positions = {
        "Right Side": {"left": Inches(6.5), "top": Inches(2), "width": Inches(3)},
        "Left Side": {"left": Inches(0.5), "top": Inches(2), "width": Inches(3)},
        "Top Right Corner": {"left": Inches(8), "top": Inches(0.5), "width": Inches(1.5)},
        "Bottom": {"left": Inches(3.5), "top": Inches(5.5), "width": Inches(3)},
        "Center": {"left": Inches(3.5), "top": Inches(2.5), "width": Inches(3)}
    }
    
    img_pos = positions.get(image_position, positions["Right Side"])
    
    if show_progress:
        progress_bar = st.progress(0)
        status_text = st.empty()
    
    for idx, slide_data in enumerate(slides_content):
        if show_progress:
            status_text.text(f"Creating slide {idx + 1}/{len(slides_content)}...")
            progress_bar.progress((idx + 1) / len(slides_content))
        
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = color_scheme["bg"]
        
        if logo_data:
            try:
                logo_stream = io.BytesIO(logo_data)
                slide.shapes.add_picture(logo_stream, Inches(9), Inches(0.2), width=Inches(0.8))
            except:
                pass
        
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8.5), Inches(1))
        title_frame = title_box.text_frame
        title_frame.text = slide_data["title"]
        title_frame.paragraphs[0].font.size = Pt(36 if idx == 0 else 28)
        title_frame.paragraphs[0].font.bold = True
        title_frame.paragraphs[0].font.color.rgb = color_scheme["accent"]
        title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER if idx == 0 else PP_ALIGN.LEFT
        
        if idx > 0 and slide_data.get("bullets"):
            bullet_width = Inches(5.5) if image_mode == "With Images" else Inches(9)
            bullet_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), bullet_width, Inches(4.5))
            text_frame = bullet_box.text_frame
            text_frame.word_wrap = True
            
            for bullet in slide_data["bullets"]:
                p = text_frame.add_paragraph()
                p.text = bullet
                p.level = 0
                p.font.size = Pt(18)
                p.font.color.rgb = color_scheme["text"]
                p.space_after = Pt(12)
        
        if idx == 0:
            subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(3), Inches(9), Inches(1))
            subtitle_frame = subtitle_box.text_frame
            subtitle_frame.text = f"{category} Presentation | {audience}"
            subtitle_frame.paragraphs[0].font.size = Pt(20)
            subtitle_frame.paragraphs[0].font.color.rgb = color_scheme["text"]
            subtitle_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        
        if slide_data.get("speaker_notes"):
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = slide_data["speaker_notes"]
        
        if idx > 0 and image_mode == "With Images":
            image_prompt = slide_data.get("image_prompt", "")
            
            image_data = get_topic_relevant_image(
                main_topic=topic,
                slide_title=slide_data["title"],
                image_prompt=image_prompt,
                google_api_key=google_api_key,
                google_cx=google_cx,
                use_unsplash=use_unsplash,
                use_pexels=use_pexels,
                pexels_key=pexels_key
            )
            
            if image_data:
                try:
                    image_stream = io.BytesIO(image_data)
                    slide.shapes.add_picture(
                        image_stream, 
                        img_pos["left"], 
                        img_pos["top"], 
                        width=img_pos["width"]
                    )
                except:
                    pass
            
            time.sleep(0.3)
    
    if show_progress:
        progress_bar.progress(1.0)
        status_text.text("✅ Presentation created!")
    
    return prs

# ============================================================================
# INITIALIZE SESSION STATE
# ============================================================================

if 'generation_count' not in st.session_state:
    st.session_state.generation_count = 0
if 'total_slides' not in st.session_state:
    st.session_state.total_slides = 0
if 'slides_content' not in st.session_state:
    st.session_state.slides_content = None
if 'google_searches_used' not in st.session_state:
    st.session_state.google_searches_used = 0
if 'templates' not in st.session_state:
    st.session_state.templates = {}
if 'selected_template' not in st.session_state:
    st.session_state.selected_template = None
if 'generation_history' not in st.session_state:
    st.session_state.generation_history = []

# ============================================================================
# PROFESSIONAL CSS
# ============================================================================

st.markdown("""
<style>
    .main {
        background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
    }
    
    .main-header {
        font-size: 2.8rem;
        font-weight: 800;
        background: linear-gradient(120deg, #1f77b4, #667eea, #764ba2);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-align: center;
        margin-bottom: 0.5rem;
    }
    
    .sub-header {
        text-align: center;
        color: #666;
        font-size: 1.1rem;
        margin-bottom: 2rem;
    }
    
    .dashboard-card {
        background: white;
        padding: 1.5rem;
        border-radius: 15px;
        box-shadow: 0 4px 20px rgba(0,0,0,0.08);
        border: 1px solid rgba(0,0,0,0.05);
        transition: transform 0.3s ease;
    }
    
    .dashboard-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 30px rgba(0,0,0,0.12);
    }
    
    .metric-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 1.2rem;
        border-radius: 12px;
        color: white;
        text-align: center;
        box-shadow: 0 4px 15px rgba(102,126,234,0.4);
    }
    
    .metric-value {
        font-size: 2rem;
        font-weight: 700;
        margin: 0.5rem 0;
    }
    
    .metric-label {
        font-size: 0.85rem;
        opacity: 0.9;
    }
    
    .form-section {
        background: white;
        padding: 1.5rem;
        border-radius: 15px;
        margin: 1rem 0;
        border-left: 5px solid #667eea;
    }
    
    .download-section {
        background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);
        padding: 2rem;
        border-radius: 20px;
        margin: 2rem 0;
        text-align: center;
        color: white;
        box-shadow: 0 10px 30px rgba(17,153,142,0.3);
    }
    
    .activity-card {
        background: #f5f5f5;
        padding: 12px;
        border-radius: 6px;
        margin: 8px 0;
        border-left: 4px solid #1f77b4;
    }
    
    .history-item {
        background: #f8f9fa;
        padding: 1rem;
        border-radius: 10px;
        margin: 0.5rem 0;
        border-left: 4px solid #667eea;
    }
</style>
""", unsafe_allow_html=True)

# ============================================================================
# SIDEBAR
# ============================================================================

with st.sidebar:
    st.markdown("### ⚙️ Configuration")
    
    with st.expander("🔑 API Keys", expanded=True):
        claude_api_key = st.text_input("OpenRouter API Key", type="password")
        
        model_choice = st.selectbox(
            "AI Model",
            [
                "Free Model (Google Gemini Flash)",
                "Free Model (Meta Llama 3.2)",
                "Free Model (Mistral 7B)",
                "Groq (Llama 3.3 70B) - FREE & FAST",
                "Groq (Mixtral 8x7B) - FREE",
                "Grok-4 Latest (xAI)",
                "Grok-3 (xAI)",
                "Grok-2 (xAI)",
                "Claude 3.5 Sonnet (Paid)"
            ]
        )
        
        groq_api_key = None
        if "Groq" in model_choice:
            groq_api_key = st.text_input("Groq API Key (FREE)", type="password", key="groq_key")
            if groq_api_key:
                st.success("✅ Groq configured!")
        
        grok_api_key = None
        if "Grok" in model_choice:
            grok_api_key = st.text_input("Grok/xAI API Key", type="password", key="grok_key")
            if grok_api_key:
                st.success("✅ Grok configured!")
    
    with st.expander("🖼️ Image Configuration"):
        google_api_key = st.text_input("Google API Key", type="password")
        google_cx = st.text_input("Google CX ID", placeholder="6386765a3a8ed49a9")
        
        if google_api_key and google_cx:
            st.success("✅ Google configured!")
        
        use_unsplash_fallback = st.checkbox("Unsplash", value=True)
        use_pexels_fallback = st.checkbox("Pexels", value=False)
        
        if use_pexels_fallback:
            pexels_api_key = st.text_input("Pexels API Key", type="password")
        else:
            pexels_api_key = None
    
    with st.expander("🏢 Branding"):
        logo_file = st.file_uploader("Company Logo", type=["png", "jpg", "jpeg"])
        logo_data = None
        if logo_file:
            logo_data = logo_file.read()
            st.success("✅ Logo uploaded!")
    
    st.markdown("---")
    
    st.markdown("### 📊 Session Stats")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-label">Generated</div>
            <div class="metric-value">{st.session_state.generation_count}</div>
        </div>
        """, unsafe_allow_html=True)
    with col2:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-label">Total Slides</div>
            <div class="metric-value">{st.session_state.total_slides}</div>
        </div>
        """, unsafe_allow_html=True)

# ============================================================================
# MAIN DASHBOARD
# ============================================================================

st.markdown('<div class="main-header">📊 AI PowerPoint Generator Pro</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Create stunning presentations with AI-powered content</div>', unsafe_allow_html=True)

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📝 Create", 
    "📁 Templates", 
    "📊 Bulk Generate",
    "📜 History",
    "⚙️ Settings"
])

# ============================================================================
# CREATE TAB
# ============================================================================

with tab1:
    st.markdown("### 🚀 Quick Start with Templates")
    
    preset_templates = get_preset_templates()
    cols = st.columns(3)
    
    for idx, (key, template) in enumerate(preset_templates.items()):
        with cols[idx % 3]:
            if st.button(
                f"{template['name']}\n{template['description']}", 
                key=f"preset_{key}",
                use_container_width=True
            ):
                st.session_state.selected_template = template
    
    st.markdown("---")
    
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown('<div class="form-section">', unsafe_allow_html=True)
        st.markdown("📝 Content Details", unsafe_allow_html=True)
        
        topic = st.text_input("Topic *", placeholder="e.g., AI in Healthcare", key="user_topic")
        
        if st.session_state.selected_template:
            t = st.session_state.selected_template
            default_category = t.get('category', 'Business')
            default_slides = t.get('slide_count', 6)
            default_tone = t.get('tone', 'Formal')
            default_audience = t.get('audience', 'Corporate')
            default_theme = t.get('theme', 'Corporate Blue')
            default_image_mode = t.get('image_mode', 'With Images')
            default_language = t.get('language', 'English')
        else:
            default_category = 'Business'
            default_slides = 6
            default_tone = 'Formal'
            default_audience = 'Corporate'
            default_theme = 'Corporate Blue'
            default_image_mode = 'With Images'
            default_language = 'English'
        
        categories = ["Business", "Pitch", "Marketing", "Technical", "Academic", "Training", "Sales"]
        category = st.selectbox("Category *", categories, key="user_category")
        
        col1_1, col1_2 = st.columns(2)
        with col1_1:
            slide_count = st.number_input("Slides *", min_value=3, max_value=20, value=default_slides, key="user_slides")
        with col1_2:
            languages = ["English", "Hindi (हिंदी)", "Spanish", "French", "German"]
            language = st.selectbox("Language", languages, key="user_lang")
        
        tones = ["Formal", "Neutral", "Inspirational", "Educational", "Persuasive"]
        tone = st.selectbox("Tone *", tones, key="user_tone")
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with col2:
        st.markdown('<div class="form-section">', unsafe_allow_html=True)
        st.markdown("🎨 Design & Style", unsafe_allow_html=True)
        
        audiences = ["Investors", "Students", "Corporate", "Clients", "Managers"]
        audience = st.selectbox("Target Audience *", audiences, key="user_audience")
        
        themes_list = ["Corporate Blue", "Gradient Modern", "Minimal Dark", "Pastel Soft", "Professional Green", "Elegant Purple"]
        theme = st.selectbox("Visual Theme *", themes_list, key="user_theme")
        
        image_modes = ["With Images", "No Images"]
        image_mode = st.selectbox("Image Mode *", image_modes, key="user_imgmode")
        
        if image_mode == "With Images":
            image_position = st.selectbox("Image Position", ["Right Side", "Left Side", "Top Right Corner", "Bottom", "Center"], key="user_imgpos")
        else:
            image_position = "Right Side"
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with st.expander("➕ Additional Options"):
        key_points = st.text_area("Key Points", placeholder="- Point 1\n- Point 2", key="user_keypoints")
        export_format = st.selectbox("Export Format", ["PowerPoint (.pptx)", "PowerPoint + PDF", "Google Slides (JSON)"], key="user_export")
    
    st.markdown("---")
    
    if st.button("🚀 Generate Presentation", use_container_width=True, type="primary", key="user_generate"):
        if topic:
            has_valid_api = False
            if "Groq" in model_choice and groq_api_key:
                has_valid_api = True
            elif "Grok" in model_choice and grok_api_key:
                has_valid_api = True
            elif claude_api_key:
                has_valid_api = True
            
            if has_valid_api:
                with st.spinner("🤖 Generating your presentation..."):
                    slides_content = generate_content_with_retry(
                        claude_api_key, topic, category, slide_count, 
                        tone, audience, key_points, model_choice, language,
                        grok_api_key=grok_api_key,
                        groq_api_key=groq_api_key
                    )
                    
                    if slides_content:
                        st.session_state.generation_count += 1
                        st.session_state.total_slides += len(slides_content)
                        
                        # Save to history
                        st.session_state.generation_history.append({
                            'topic': topic,
                            'slides': len(slides_content),
                            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M")
                        })
                        
                        prs = create_powerpoint(
                            slides_content, theme, image_mode,
                            google_api_key if 'google_api_key' in locals() else "",
                            google_cx if 'google_cx' in locals() else "",
                            use_unsplash_fallback, use_pexels_fallback, 
                            pexels_api_key if use_pexels_fallback and 'pexels_api_key' in locals() else None,
                            category, audience, topic, 
                            image_position, logo_data
                        )
                        
                        pptx_io = io.BytesIO()
                        prs.save(pptx_io)
                        pptx_io.seek(0)
                        
                        st.markdown("""
                        <div class="download-section">
                            <h2>🎉 Your Presentation is Ready!</h2>
                        </div>
                        """, unsafe_allow_html=True)
                        
                        st.download_button(
                            "📥 DOWNLOAD POWERPOINT",
                            pptx_io.getvalue(),
                            f"{topic.replace(' ', '_')}.pptx",
                            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                            use_container_width=True,
                            type="primary"
                        )
                        
                        st.balloons()
                        
                        with st.expander("📄 Preview Slides", expanded=True):
                            for idx, slide in enumerate(slides_content):
                                st.markdown(f"### Slide {idx + 1}: {slide['title']}")
                                if slide.get('bullets'):
                                    for bullet in slide['bullets']:
                                        st.markdown(f"• {bullet}")
                                st.markdown("---")
                        
                        with st.expander("🎓 AI Coach"):
                            issues, suggestions, score = analyze_presentation(slides_content)
                            st.metric("Quality Score", f"{score}/100")
                            if suggestions:
                                for suggestion in suggestions:
                                    st.write(f"• {suggestion}")
            else:
                st.error("⚠️ Please configure API keys in sidebar")
        else:
            st.warning("⚠️ Please enter a topic")

# ============================================================================
# TEMPLATES TAB
# ============================================================================

with tab2:
    st.markdown("### 📁 Template Manager")
    if st.session_state.templates:
        for temp_id, template in st.session_state.templates.items():
            st.markdown(f"**{template['name']}** - {template['category']} | {template['slide_count']} slides")
            if st.button("Use", key=f"use_{temp_id}"):
                st.session_state.selected_template = template
    else:
        st.info("No custom templates saved yet. Generate a presentation and save it as a template!")

# ============================================================================
# BULK GENERATE TAB
# ============================================================================

with tab3:
    st.markdown("### 📊 Bulk Generate")
    st.info("Upload CSV with multiple presentation topics")
    uploaded_csv = st.file_uploader("Upload CSV", type=['csv'], key="bulk_csv")

# ============================================================================
# HISTORY TAB
# ============================================================================

with tab4:
    st.markdown("### 📜 Generation History")
    if st.session_state.generation_history:
        for item in reversed(st.session_state.generation_history):
            st.markdown(f"""
<div class='activity-card'>
    <b>📊 {item['topic']}</b><br>
    <small>📄 {item['slides']} slides | 🕒 {item['timestamp']}</small>
</div>
            """, unsafe_allow_html=True)
    else:
        st.info("No history yet. Generate your first presentation!")

# ============================================================================
# SETTINGS TAB
# ============================================================================

with tab5:
    st.markdown("### ⚙️ Settings")
    st.info("Settings panel — customize your experience here.")

# ============================================================================
# FOOTER
# ============================================================================

st.markdown("---")
st.markdown(f"""
<div style='text-align: center; color: #666;'>
    <p>✨ AI PowerPoint Generator Pro | Version 3.0 | {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}</p>
</div>
""", unsafe_allow_html=True)
