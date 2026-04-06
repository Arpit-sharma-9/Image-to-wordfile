import os
import google.generativeai as genai
import PIL.Image
import re
from docx import Document
from docx.shared import Pt

# 🔹 1. CONFIGURATION
API_KEY = "AIzaSyARzXY04HFwHtSF-cCeEIdVUwq16TCebwI"
genai.configure(api_key=API_KEY)
model = genai.GenerativeModel('gemini-2.5-flash')

def clean_markdown(text):
    """Removes markdown bold/italic symbols to keep Word files clean."""
    # Remove bold (**) and italic (*)
    text = re.sub(r'\*\*|__', '', text)
    # Remove # for headers
    text = re.sub(r'#+\s', '', text)
    return text

def extract_math_from_image(image_path):
    try:
        img = PIL.Image.open(image_path)
        # Updated prompt for cleaner, non-markdown output
        prompt = (
            "Transcribe this math worksheet exactly. "
            "1. Do NOT use markdown bolding (no ** symbols). "
            "2. Use LaTeX for all math: use $...$ for inline and $$...$$ for matrices/blocks. "
            "3. Ensure matrices and determinants are written in full LaTeX code. "
            "4. Keep the exact question numbering and options (a, b, c, d) on new lines."
        )
        response = model.generate_content([prompt, img])
        return response.text
    except Exception as e:
        print(f"❌ Error processing image {image_path}: {e}")
        return None

def main():
    input_folder = input("Enter input folder path: ").strip()
    output_folder = input("Enter output folder path: ").strip()

    if not os.path.exists(input_folder):
        print("❌ Input folder not found!")
        return

    os.makedirs(output_folder, exist_ok=True)
    supported_formats = ('.png', '.jpg', '.jpeg', '.bmp', '.tiff')
    files = [f for f in os.listdir(input_folder) if f.lower().endswith(supported_formats)]

    for file_name in files:
        input_path = os.path.join(input_folder, file_name)
        
        doc = Document()
        # Set a standard font for math readability
        style = doc.styles['Normal']
        style.font.name = 'Arial'
        style.font.size = Pt(11)

        print(f"📄 Processing: {file_name}...")
        raw_text = extract_math_from_image(input_path)

        if raw_text:
            # Clean the text before saving
            clean_text = clean_markdown(raw_text)
            
            # Add text to document line by line to preserve spacing
            for line in clean_text.split('\n'):
                doc.add_paragraph(line)
            
            output_path = os.path.join(output_folder, os.path.splitext(file_name)[0] + ".docx")
            doc.save(output_path)
            print(f"✅ Saved Word file: {output_path}")
        else:
            print(f"⚠️ Failed for {file_name}")

    print("🎉 Done! Check your output folder.")

if __name__ == "__main__":
    main()
