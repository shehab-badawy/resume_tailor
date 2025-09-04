import os
import re
import json
import docx
from docx.shared import Pt
import google.generativeai as genai

# --- Configuration ---
try:
    genai.configure(api_key=os.environ["GEMINI_API_KEY"])
except KeyError:
    print("FATAL: GEMINI_API_KEY environment variable not set.")
    print("Please set the environment variable and try again.")
    exit()

# --- File Paths ---
BASE_RESUME_PATH = "base_resume.docx"
TRANSCRIPT_PATH = "transcript.txt"
TEMPLATE_PATH = "template.docx"
OUTPUT_FOLDER = "generated_resumes"

# --- Main Job Description to Target ---
job_description = ""

# --- Helper Functions ---

def read_text_from_file(filepath):
    """Reads all text from a .docx or .txt file."""
    if not os.path.exists(filepath):
        print(f"Error: File not found at {filepath}")
        return None
    try:
        if filepath.endswith('.docx'):
            doc = docx.Document(filepath)
            return '\n'.join([para.text for para in doc.paragraphs])
        elif filepath.endswith('.txt'):
            with open(filepath, 'r', encoding='utf-8') as f:
                return f.read()
    except Exception as e:
        print(f"Error reading file {filepath}: {e}")
        return None

def generate_tailored_content(base_resume, transcript, job_desc):
    """Calls the Gemini API to generate highly structured, formatted content."""
    print("Calling Gemini API for final polished content...")
    model = genai.GenerativeModel('gemini-2.5-pro')
    prompt = f"""
    You are an expert career coach and resume writer, specializing in tailoring resumes for technology roles. Analyze the candidate's comprehensive resume, their academic transcript, and a specific job description. Your task is to generate a single, valid JSON object containing perfectly tailored and formatted content for a new, targeted one-page resume.

    --- BASE RESUME ---
    {base_resume}
    --- END BASE RESUME ---

    --- ACADEMIC TRANSCRIPT ---
    {transcript}
    --- END ACADEMIC TRANSCRIPT ---

    --- JOB DESCRIPTION ---
    {job_desc}
    --- END JOB DESCRIPTION ---

    **CRITICAL INSTRUCTION:** You MUST generate a single, valid JSON object. Adhere STRICTLY to the word counts specified for each field.

    **JSON Schema and Constraints:**
    - "FIT_ANALYSIS": An object with two keys: "recommendation" (a string: "Yes", "No", or "Maybe") and "reasoning" (a string explaining the match quality in 50-60 words).
    - "SUMMARY": A single string for the professional summary. Use markdown `**word**` for bolding key skills that match the job description. **STRICT WORD COUNT: 40-45 words.**
    - "SKILLS": An array of 4 to 5 strings. Each string is a category and its skills, formatted like "**Category:** Skill 1, Skill 2". The first category MUST be the most relevant to the job.
    - "RELEVANT_PROJECTS": An array of **exactly 3** strings. Select the three most relevant projects and order them by importance. Each string MUST be in the format: "**Project Title (New, Tailored Subtitle)** – A rewritten description highlighting its relevance." **STRICT WORD COUNT: 35-40 words PER description.**
    - "EXPERIENCE_PANTHEONS_BULLETS": An array of **exactly 2** strings for accomplishments, rewritten to align with the job description. **STRICT WORD COUNT: 15-20 words PER bullet.**
    - "EXPERIENCE_CTN_BULLETS": An array of **exactly 1** string for an accomplishment, rewritten to align with the job description. **STRICT WORD COUNT: 15-20 words.**
    - "MASTERS_COURSES": A string of up to 2 of the most relevant course names with their grades. Only include if HIGHLY relevant; otherwise, return an empty string "".
    - "BACHELORS_COURSES": A string of up to 4 of the most relevant course names with their grades. Only include if HIGHLY relevant; otherwise, return an empty string "".
    - "COMPANY_NAME": A string with the company name, replacing spaces with underscores (e.g., "Big_Tech_Corp"). If not found, return "UNK".
    - "COVER_LETTER": Generate a complete, concise, and professional cover letter as a single string with `\\n` for newlines. **STRICT TOTAL WORD COUNT: 150-180 words.**
    - **Salutation:** Must begin with `Dear Hiring Manager of [Company Name],\\n\\n`.
    - **Paragraph 1 (Interest & Hook):** Express strong interest in the `[Job Title]` role and highlight 1-2 compelling qualifications. **(Approx. 40-50 words)**
    - **Paragraph 2 (Logistics):** Clearly state eligibility for a 3-year Post-Graduation Work Permit (PGWP) and the right to work under 'maintained status' upon application. Analyze the 'Location' from the job description: if it is **not** Ottawa, ON, state willingness to relocate; if it **is** Ottawa, do not mention relocation. **(Approx. 50-60 words)**
    - **Closing:** The letter must conclude *exactly* with the following text, preserving line breaks: `\\nI am eager to discuss how my skills in [mention 1-2 key skills] can benefit your team. Thank you for your time and consideration.\\n\\nSincerely,\\nShehab Radwan`
    """
    try:
        response = model.generate_content(prompt)
        json_text = response.text.strip().replace("```json", "").replace("```", "")
        return json.loads(json_text)
    except Exception as e:
        print(f"An error occurred during API call or JSON parsing: {e}")
        print(f"Raw API Response Text:\n{response.text if 'response' in locals() else 'No response'}")
        return None

def delete_paragraph(paragraph):
    """Helper function to remove a paragraph from the document."""
    p_element = paragraph._element
    p_element.getparent().remove(p_element)

def add_formatted_runs(paragraph, text):
    """Clears a paragraph and adds new formatted text (runs)."""
    # Preserve the bullet point prefix if it exists by capturing it
    prefix_match = re.match(r'^\s*[•◦]\s*', paragraph.text)
    prefix = prefix_match.group(0) if prefix_match else ""
    
    paragraph.clear()
    paragraph.text = prefix

    parts = re.split(r'(\*\*.*?\*\*)', text)
    for part in parts:
        run = paragraph.add_run(part.replace('**', ''))
        if part.startswith('**'):
            run.bold = True
        run.font.name = 'Cambria'

def replace_placeholders_advanced(template_path, output_path, replacements):
    """Replaces placeholders by populating the template's pre-formatted structure."""
    try:
        doc = docx.Document(template_path)
        
        paragraphs_to_delete = []

        # Map base placeholder names to the AI-generated content lists
        placeholder_map = {
            'SKILLS': replacements.get('SKILLS', []),
            'RELEVANT_PROJECTS': replacements.get('RELEVANT_PROJECTS', []),
            'EXPERIENCE_CTN_BULLET': replacements.get('EXPERIENCE_CTN_BULLETS', []),
            'EXPERIENCE_PANTHEONS_BULLET': replacements.get('EXPERIENCE_PANTHEONS_BULLETS', [])
        }

        for p in doc.paragraphs:
            text = p.text
            if '{{SUMMARY}}' in text:
                add_formatted_runs(p, replacements.get("SUMMARY", ""))
            
            elif '{{MASTERS_COURSES}}' in text or '{{BACHELORS_COURSES}}' in text:
                key = 'MASTERS_COURSES' if 'MASTERS' in text else 'BACHELORS_COURSES'
                courses_str = replacements.get(key, "")
                if courses_str and courses_str.strip():
                    full_text = "Relevant Coursework: " + courses_str
                    p.clear() # Clear the placeholder
                    run = p.add_run(full_text)
                    run.font.name = 'Cambria'
                    run.font.size = Pt(9) # Set a smaller font size, e.g., 9pt
                    run.italic = True
                else:
                    paragraphs_to_delete.append(p)
            
            else:
                # Check for numbered placeholders like {{SKILLS1}}, {{PROJECT2}}, etc.
                match = re.search(r'\{\{([A-Z_]+)(\d*)\}\}', text)
                if match:
                    base_key = match.group(1)
                    # Handle template error where PANTHEONS has two BULLET1 placeholders
                    if base_key == "EXPERIENCE_PANTHEONS_BULLET1":
                        base_key = "EXPERIENCE_PANTHEONS_BULLET"
                        
                    number = int(match.group(2)) if match.group(2) else 1
                    
                    item_list = placeholder_map.get(base_key)
                    
                    if item_list and number <= len(item_list):
                        # Get the item from the list (adjusting for 1-based index)
                        item_text = item_list[number - 1]
                        add_formatted_runs(p, item_text)
                    else:
                        # If no content for this placeholder, mark for deletion
                        paragraphs_to_delete.append(p)

        # Safely delete paragraphs after iteration is complete
        for p in paragraphs_to_delete:
            delete_paragraph(p)

        # Final pass to ensure zero spacing for a tight layout
        for para in doc.paragraphs:
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.space_before = Pt(0)

        doc.save(output_path)
        print(f"\nSuccessfully created formatted resume: {output_path}")
    except Exception as e:
        print(f"Error creating the formatted docx file: {e}")

# --- Main Execution Logic ---
if __name__ == "__main__":
    print("Starting resume tailoring process...")
    base_resume = read_text_from_file(BASE_RESUME_PATH)
    transcript = read_text_from_file(TRANSCRIPT_PATH)
    if not base_resume or not transcript: exit()

    tailored_content = generate_tailored_content(base_resume, transcript, job_description)
    if not tailored_content: exit()

    fit_analysis = tailored_content.get("FIT_ANALYSIS", {})
    cover_letter =  tailored_content.get("COVER_LETTER", "")
    print(cover_letter)
    print("\n--- Fit Analysis ---")
    print(f"Recommendation to Apply: {fit_analysis.get('recommendation', 'Error')}")
    print(f"Reasoning: {fit_analysis.get('reasoning', 'No reasoning provided.')}")
    print("--------------------")

    condition = fit_analysis.get('recommendation', 'Error') == "Yes" or fit_analysis.get('recommendation', 'Error') == "Maybe"
    if condition == True:
        try:
            job_title_match = re.search(r"Job Title:\s*(.*)", job_description, re.IGNORECASE)
            job_title = job_title_match.group(1).strip() if job_title_match else "Tailored_Resume"
            safe_job_title = re.sub(r'[\\/*?:"<>|]', "", job_title).replace(" ", "_")
            output_filename = f"{safe_job_title}.docx"
        except Exception:
            output_filename = "Tailored_Resume.docx"

        if not os.path.exists(OUTPUT_FOLDER): os.makedirs(OUTPUT_FOLDER)
        output_filepath = os.path.join(OUTPUT_FOLDER, output_filename)
        
        content_for_doc = {k: v for k, v in tailored_content.items() if k != "FIT_ANALYSIS"}
        replace_placeholders_advanced(TEMPLATE_PATH, output_filepath, content_for_doc)
    else:
        print("Resume generation cancelled because not recommended.")

