import sys
import os
import re

# --- PyQt6 Imports ---
from PyQt6.QtWidgets import (QApplication, QWidget, QVBoxLayout, 
                             QPushButton, QLabel, QPlainTextEdit)
from PyQt6.QtCore import QObject, QThread, pyqtSignal
from PyQt6.QtGui import QFont

# --- Import the backend logic ---
import resume_logic as core_logic
from convert import convert_word_to_pdf

# --- Imports for Word document creation ---
import docx
from docx.shared import Pt
def create_word_document(filename, content):
    """Creates a .docx file with the given content and specific formatting."""
    try:
        doc = docx.Document()
        # Split content by newlines to create separate paragraphs, preserving spacing
        for line in content.split('\n'):
            p = doc.add_paragraph()
            # Add the text to a run within the paragraph
            run = p.add_run(line)
            font = run.font
            font.name = 'Cambria'
            font.size = Pt(11)
            # Remove default paragraph spacing for a cleaner look
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)

        doc.save("./generated_resumes/"+filename+".docx")
        return (True, f"Successfully created document: {filename}")
    except Exception as e:
        return (False, f"Error creating document {filename}: {e}")

# =============================================================================
#  GUI WORKER for Multithreading
# =============================================================================

class Worker(QObject):
    """
    Runs the resume generation task in a separate thread by calling
    functions from the resume_logic module.
    """
    progress = pyqtSignal(str)
    finished = pyqtSignal(str)
    
    def __init__(self, job_description):
        super().__init__()
        self.job_description = job_description

    def run(self):
        """Main worker logic that calls functions from core_logic."""
        self.progress.emit("--- Starting Resume Generation ---")
        
        self.progress.emit("Step 1/4: Reading base resume and transcript...")
        base_resume = core_logic.read_text_from_file(core_logic.BASE_RESUME_PATH)
        transcript = core_logic.read_text_from_file(core_logic.TRANSCRIPT_PATH)

        if "Error:" in base_resume or "Error:" in transcript:
            self.finished.emit(f"Failed to read files:\n{base_resume}\n{transcript}")
            return
            
        self.progress.emit("Step 2/4: Calling Gemini API... (This may take a moment)")
        print(self.job_description)
        tailored_content = core_logic.generate_tailored_content(
            base_resume, transcript, self.job_description
        )
        print(tailored_content)
        api_success = True
        if not api_success:
            self.finished.emit(f"API call failed.\n{tailored_content}")
            return
            
        fit_analysis = tailored_content.get("FIT_ANALYSIS", {})
        cover_letter = tailored_content.get("COVER_LETTER", "No cover letter generated.")
        
        self.progress.emit(f"\n--- AI Fit Analysis ---\nRecommendation: {fit_analysis.get('recommendation', 'N/A')}\nReasoning: {fit_analysis.get('reasoning', 'N/A')}")
        self.progress.emit(f"\n--- Generated Cover Letter ---\n{cover_letter}\n----------------------------")

        if fit_analysis.get('recommendation', 'No') not in ["Yes", "Maybe"]:
            self.finished.emit("Process stopped: AI does not recommend applying.")
            return

        self.progress.emit("\nStep 3/4: Preparing to generate DOCX file...")
        company_name = tailored_content.get('COMPANY_NAME', False)
        if company_name:
            output_filename = "ShehabRadwan_Resume_"+company_name
            create_word_document("cover_letter_"+company_name, cover_letter)
        else:
            output_filename = "ShehabRadwan_Resume_"+"no_name"
            create_word_document("cover_letter_no_name", cover_letter)

        if not os.path.exists(core_logic.OUTPUT_FOLDER):
            os.makedirs(core_logic.OUTPUT_FOLDER)
        output_filepath = os.path.join(core_logic.OUTPUT_FOLDER, output_filename)
        convert_word_to_pdf

        self.progress.emit(f"Step 4/4: Saving resume to {output_filepath}.docx")
        
        content_for_doc = {k: v for k, v in tailored_content.items() if k != "FIT_ANALYSIS"}
        
        core_logic.replace_placeholders_advanced(
            core_logic.TEMPLATE_PATH, output_filepath + ".docx", content_for_doc
        )
        convert_word_to_pdf(output_filepath + ".docx", output_filepath + ".pdf")

        self.finished.emit(f"\n--- Generation Complete ---\n")

# =============================================================================
#  MAIN GUI APPLICATION
# =============================================================================

class ResumeGeneratorApp(QWidget):
    def __init__(self):
        super().__init__()
        # --- FIX 1: Initialize thread and worker as None ---
        self.thread = None
        self.worker = None
        self.initUI()

    def initUI(self):
        self.setWindowTitle('AI Resume Tailor')
        self.setGeometry(100, 100, 800, 700)
        layout = QVBoxLayout()

        jd_label = QLabel('Paste the Full Job Description Below:')
        jd_label.setFont(QFont('Arial', 12))
        self.jd_input = QPlainTextEdit()
        self.jd_input.setPlaceholderText("Job Title: ...\nCompany: ...\nLocation: ...")
        
        self.generate_button = QPushButton('✨ Generate Tailored Resume')
        self.generate_button.setFixedHeight(40)
        self.generate_button.setFont(QFont('Arial', 11, QFont.Weight.Bold))
        self.generate_button.clicked.connect(self.start_generation)

        log_label = QLabel('Output & Logs:')
        log_label.setFont(QFont('Arial', 12))
        self.output_log = QPlainTextEdit()
        self.output_log.setReadOnly(True)
        self.output_log.setFont(QFont('Courier New', 10))

        layout.addWidget(jd_label)
        layout.addWidget(self.jd_input, 2)
        layout.addWidget(self.generate_button)
        layout.addWidget(log_label)
        layout.addWidget(self.output_log, 3)
        self.setLayout(layout)

    def start_generation(self):
        # The button being disabled is our primary guard against starting a new thread
        # while one is running. The main fix is in the cleanup.
        
        job_description = self.jd_input.toPlainText().strip()
        if not job_description:
            self.output_log.setPlainText("Error: Job Description cannot be empty.")
            return
            
        self.generate_button.setEnabled(False)
        self.generate_button.setText("🧠 Generating...")
        self.output_log.clear()

        # Create new instances for the new run
        self.thread = QThread()
        self.worker = Worker(job_description)
        self.worker.moveToThread(self.thread)

        # --- FIX 2: Refined signal connections ---
        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self.append_log)
        self.worker.finished.connect(self.on_worker_finished) # Handles UI updates
        
        # Proper cleanup sequence: worker finishes -> tells thread to quit
        self.worker.finished.connect(self.thread.quit)
        # Schedule both for deletion after they are done
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)
        
        # This new connection is key: it cleans up our Python references
        # *after* the QThread has confirmed it's finished.
        self.thread.finished.connect(self.on_thread_finished)
        
        self.thread.start()

    def append_log(self, text):
        self.output_log.appendPlainText(text)

    def on_worker_finished(self, message):
        """
        This slot handles tasks that should happen immediately when the
        worker's run() method is complete (like updating the UI).
        """
        self.append_log(message)
        self.generate_button.setEnabled(True)
        self.generate_button.setText('✨ Generate Tailored Resume')

    def on_thread_finished(self):
        """
        --- FIX 3: New cleanup slot ---
        This slot is called *after* the thread has fully terminated.
        It's the safest place to nullify our references.
        """
        self.append_log("\n--- System Ready for Next Job ---")
        self.thread = None
        self.worker = None

if __name__ == '__main__':
    app = QApplication(sys.argv)
    ex = ResumeGeneratorApp()
    ex.show()
    sys.exit(app.exec())
