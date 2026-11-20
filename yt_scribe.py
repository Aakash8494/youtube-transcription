import warnings
warnings.filterwarnings("ignore")

import os
import re
import time
import urllib.parse
import requests
import yt_dlp
from youtube_transcript_api import YouTubeTranscriptApi
from google import genai
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_LINE_SPACING
from dotenv import load_dotenv

# ================= CONFIGURATION =================
load_dotenv()

LLM_CHOICE = os.getenv("LLM_CHOICE", "gemini").lower()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash") 

OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434/api/generate")
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "llama3")

ENV_YOUTUBE_URL = os.getenv("YOUTUBE_URL", "").strip()
# =================================================

SYSTEM_PROMPT = """
Act as an expert text formatter.
You will be provided with a text file containing a YouTube video Title, URL, and its raw transcript.
Process the provided text using these strict rules:

Title & URL First:
Extract the "Title" and "URL" from the top of the provided text file and place them at the very beginning of your output.
Leave a blank line after the URL before starting the transcript content.

Group & Headings:
Group the sentences into logical sections when a new idea begins.
Add a short, relevant heading above each section.

Line Breaks:
Start a new line immediately after every period (full stop). Each sentence must begin on its own distinct line.

Strictly Verbatim:
Keep the exact spoken words.
Do not add, delete, or summarize anything from the main transcript.

Hindi to Hinglish:
Transliterate all Hindi script (Devanagari) into Hinglish.
The final output must use 100% English alphabets.

Bold Keywords:
Bold important keywords or phrases to make the text scannable.

No Fluff:
Output ONLY the final formatted text.
Do not add greetings, introductory remarks, or concluding commentary.
"""

def sanitize_filename(name):
    return re.sub(r'[\\/*?:"<>|]', "", name).strip()

def extract_video_id(url):
    """Extracts the 11-character YouTube video ID."""
    # Match standard URLs
    regex = r"(?:v=|\/|youtu\.be\/)([0-9A-Za-z_-]{11})"
    match = re.search(regex, url)
    if match:
        return match.group(1)
    
    # If the URL passed is already just an 11-char ID
    if len(url) == 11 and re.match(r"^[0-9A-Za-z_-]{11}$", url):
        return url
        
    return None

def get_video_or_playlist_urls(url):
    """Detects if URL is a single video or playlist and extracts video URLs."""
    print("Fetching URL details...")
    
    parsed_url = urllib.parse.urlparse(url)
    query_params = urllib.parse.parse_qs(parsed_url.query)
    
    # Force playlist extraction if 'list' is in the URL
    if 'list' in query_params:
        playlist_id = query_params['list'][0]
        url = f"https://www.youtube.com/playlist?list={playlist_id}"
        print(f"Playlist parameter detected. Fetching entire playlist: {url}")

    ydl_opts = {
        'quiet': True, 
        'extract_flat': True,
        'nocheckcertificate': True,
        'ignoreerrors': True  # Skip unavailable videos
    }
    
    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=False)
            
            if not info:
                return None, None, []
            
            if 'entries' in info:
                # It's a playlist
                playlist_title = info.get('title', 'Unknown_Playlist')
                uploader = info.get('uploader', 'Unknown_Channel')
                urls = []
                for entry in info['entries']:
                    if not entry:
                        continue
                    vid_url = entry.get('url') or entry.get('id')
                    if vid_url:
                        # Ensure absolute URL
                        if not vid_url.startswith('http'):
                            vid_url = f"https://www.youtube.com/watch?v={vid_url}"
                        urls.append(vid_url)
                return playlist_title, uploader, urls
            else:
                # Single video
                return None, info.get('uploader', 'Unknown_Channel'), [url]
    except Exception as e:
        print(f"Error fetching URL info: {e}")
        return None, None, []

def get_video_info(url):
    video_id = extract_video_id(url)
    if not video_id:
        print(f"Error: Could not extract Video ID from URL: {url}")
        return None, None, None, None
    
    title = "Unknown Title"
    channel_name = "Unknown Channel"

    try:
        ydl_opts = {
            'quiet': True, 
            'extract_flat': True,
            'nocheckcertificate': True,
            'compat_opts': ['no-youtube-unavailable-videos']
        }
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=False)
            title = info.get('title', 'Unknown Title')
            channel_name = info.get('uploader', 'Unknown Channel')
    except Exception:
        pass # Proceed with defaults

    try:
        ytt_api = YouTubeTranscriptApi()
        try:
            transcript_list = ytt_api.fetch(video_id, languages=['en', 'hi', 'en-IN'])
        except TypeError:
            transcript_list = ytt_api.fetch(video_id)
            
        transcript_parts = []
        for item in transcript_list:
            if isinstance(item, dict):
                transcript_parts.append(item.get('text', ''))
            else:
                transcript_parts.append(getattr(item, 'text', ''))
                
        transcript_text = " ".join(transcript_parts)
    except Exception as e:
        print(f"Error fetching transcript for {video_id}: {e}")
        return None, None, None, None

    return title, channel_name, url, transcript_text

def format_with_gemini(title, url, transcript):
    if not GEMINI_API_KEY:
        print("Error: GEMINI_API_KEY environment variable not set in .env file.")
        return ""
        
    print(f"Processing with Gemini ({GEMINI_MODEL})...")
    
    client = genai.Client(api_key=GEMINI_API_KEY)
    user_content = f"Title: {title}\nURL: {url}\n\nTranscript:\n{transcript}"
    full_prompt = f"{SYSTEM_PROMPT}\n\n{user_content}"
    
    try:
        response = client.models.generate_content(
            model=GEMINI_MODEL,
            contents=full_prompt
        )
        return response.text
    except Exception as e:
        print(f"Gemini API Error: {e}")
        return ""

def format_with_local_llm(title, url, transcript):
    print(f"Processing with Local LLM ({OLLAMA_MODEL}) via {OLLAMA_URL}...")
    user_content = f"Title: {title}\nURL: {url}\n\nTranscript:\n{transcript}"
    full_prompt = f"{SYSTEM_PROMPT}\n\n{user_content}"
    payload = {"model": OLLAMA_MODEL, "prompt": full_prompt, "stream": False}
    
    try:
        response = requests.post(OLLAMA_URL, json=payload)
        response.raise_for_status()
        return response.json().get("response", "")
    except requests.exceptions.RequestException as e:
        print(f"Error connecting to local LLM: {e}")
        return ""

def init_word_doc():
    doc = Document()
    # Apply 0.5 inch margins to all sides
    section = doc.sections[0]
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    return doc

def append_to_doc(doc, formatted_text):
    for line in formatted_text.split('\n'):
        line = line.strip()
        p = doc.add_paragraph()
        
        # Zero padding between lines and single line spacing
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        
        # Handle empty lines naturally (creates a gap at 5.5pt height)
        if not line:
            run = p.add_run()
            run.font.size = Pt(5.5)
            continue

        is_heading = False
        if line.startswith('#'):
            line = re.sub(r'^#+\s*', '', line)
            is_heading = True

        parts = line.split('**')
        for i, part in enumerate(parts):
            if part:
                run = p.add_run(part)
                run.font.size = Pt(5.5) # Exactly 5.5pt font size
                if i % 2 != 0 or is_heading: 
                    run.bold = True

def main():
    if ENV_YOUTUBE_URL:
        print(f"Using YouTube URL from .env: {ENV_YOUTUBE_URL}")
        input_url = ENV_YOUTUBE_URL
    else:
        input_url = input("Enter YouTube Video or Playlist URL: ")
    
    # Extract URLs (handles both single video and playlist)
    playlist_title, uploader, video_urls = get_video_or_playlist_urls(input_url)
    
    if not video_urls:
        print("No videos found or failed to parse URL.")
        return

    is_playlist = len(video_urls) > 1
    if is_playlist:
        print(f"Found Playlist: '{playlist_title}' with {len(video_urls)} videos.")

    # Initialize a single document
    doc = init_word_doc()
    saved_title = None

    # Iterate through all extracted videos
    for idx, url in enumerate(video_urls):
        if is_playlist:
            print(f"\n--- Processing Video {idx + 1} of {len(video_urls)} ---")
        else:
            print(f"\n--- Processing Video ---")
            
        title, channel_name, url, transcript = get_video_info(url)
        
        if not saved_title:
            saved_title = title # Save the first video's title as a fallback

        if not transcript:
            print(f"Skipping {url} (No transcript found).")
            continue

        if LLM_CHOICE == "gemini":
            formatted_text = format_with_gemini(title, url, transcript)
        else:
            formatted_text = format_with_local_llm(title, url, transcript)
            
        if not formatted_text:
            print(f"Failed to get formatted text for {url}.")
            continue

        # Append to the continuous document
        append_to_doc(doc, formatted_text)

        # Add a page break between videos if it's not the last one
        if is_playlist and idx < len(video_urls) - 1:
            doc.add_page_break()
            time.sleep(3) # Small delay to prevent aggressive API rate-limiting on playlists

    # Save logic
    safe_channel = sanitize_filename(uploader if uploader else "Unknown_Channel")
    
    # Decide filename based on if it's a playlist or a single video
    if is_playlist and playlist_title:
        doc_filename = f"{sanitize_filename(playlist_title)}.docx"
    else:
        doc_filename = f"{sanitize_filename(saved_title)}.docx"
        
    output_dir = os.path.join(os.getcwd(), "transcripts", safe_channel)
    os.makedirs(output_dir, exist_ok=True)
    
    output_filepath = os.path.join(output_dir, doc_filename)
    doc.save(output_filepath)
    print(f"\nSuccess! Document saved at: {output_filepath}")

if __name__ == "__main__":
    main()
