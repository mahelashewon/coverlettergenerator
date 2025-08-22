import sys
import os
from datetime import datetime
from PyQt5.QtWidgets import (QApplication, QMainWindow, QVBoxLayout, QHBoxLayout, 
                             QWidget, QLabel, QLineEdit, QTextEdit, QComboBox, 
                             QPushButton, QFileDialog, QMessageBox, QFormLayout,
                             QScrollArea, QFrame, QListWidget, QListWidgetItem)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont
from docx import Document
from docx.shared import Inches

class CoverLetterGenerator(QMainWindow):
    def __init__(self):
        super().__init__()
        self.templates = self.load_templates()
        self.init_ui()
        
    def init_ui(self):
        self.setWindowTitle("Cover Letter Generator")
        self.setGeometry(100, 100, 800, 600)
        
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        layout = QHBoxLayout(central_widget)
        
        # Left panel for input
        left_panel = self.create_input_panel()
        layout.addWidget(left_panel, 1)
        
        # Right panel for preview
        right_panel = self.create_preview_panel()
        layout.addWidget(right_panel, 1)
        
    def create_input_panel(self):
        panel = QFrame()
        panel.setFrameStyle(QFrame.StyledPanel)
        layout = QVBoxLayout(panel)
        
        # Title
        title = QLabel("Cover Letter Generator")
        title.setFont(QFont("Arial", 16, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        
        # Template selection
        template_layout = QHBoxLayout()
        template_layout.addWidget(QLabel("Template:"))
        self.template_combo = QComboBox()
        self.template_combo.addItems(list(self.templates.keys()))
        self.template_combo.currentTextChanged.connect(self.update_preview)
        template_layout.addWidget(self.template_combo)
        layout.addLayout(template_layout)
        
        # Scroll area for form
        scroll = QScrollArea()
        scroll_widget = QWidget()
        form_layout = QFormLayout(scroll_widget)
        
        # Input fields
        self.fields = {}
        self.skills_list = []
        field_names = [
            ("applicant_name", "Your Name"),
            ("applicant_address", "Your Address"),
            ("applicant_phone", "Phone Number"),
            ("applicant_email", "Email Address"),
            ("date", "Date"),
            ("company_name", "Company Name"),
            ("hiring_manager", "Hiring Manager"),
            ("job_title", "Job Title"),
            ("company_address", "Company Address"),
            ("experience", "Relevant Experience")
        ]
        
        for field_key, field_label in field_names:
            if field_key == "experience":
                widget = QTextEdit()
                widget.setMaximumHeight(80)
                widget.textChanged.connect(self.update_preview)
            else:
                widget = QLineEdit()
                if field_key == "date":
                    widget.setText(datetime.now().strftime("%B %d, %Y"))
                widget.textChanged.connect(self.update_preview)
            
            self.fields[field_key] = widget
            form_layout.addRow(field_label + ":", widget)
        
        # Skills section with add/remove functionality
        skills_label = QLabel("Key Skills:")
        form_layout.addRow(skills_label)
        
        # Skills input and add button
        skills_input_layout = QHBoxLayout()
        self.skill_input = QLineEdit()
        self.skill_input.setPlaceholderText("Enter a skill and click Add")
        add_skill_btn = QPushButton("Add")
        add_skill_btn.clicked.connect(self.add_skill)
        skills_input_layout.addWidget(self.skill_input)
        skills_input_layout.addWidget(add_skill_btn)
        
        skills_input_widget = QWidget()
        skills_input_widget.setLayout(skills_input_layout)
        form_layout.addRow(skills_input_widget)
        
        # Skills list display
        self.skills_display = QListWidget()
        self.skills_display.setMaximumHeight(100)
        remove_skill_btn = QPushButton("Remove Selected")
        remove_skill_btn.clicked.connect(self.remove_skill)
        
        form_layout.addRow(self.skills_display)
        form_layout.addRow(remove_skill_btn)
        
        # Connect Enter key to add skill
        self.skill_input.returnPressed.connect(self.add_skill)
        
        # Formatting settings
        format_label = QLabel("Document Formatting:")
        format_label.setFont(QFont("Arial", 12, QFont.Bold))
        form_layout.addRow(format_label)
        
        # Font family
        font_layout = QHBoxLayout()
        font_layout.addWidget(QLabel("Font:"))
        self.font_combo = QComboBox()
        self.font_combo.addItems(["Times New Roman", "Arial", "Calibri", "Georgia"])
        font_layout.addWidget(self.font_combo)
        font_widget = QWidget()
        font_widget.setLayout(font_layout)
        form_layout.addRow(font_widget)
        
        # Font size
        size_layout = QHBoxLayout()
        size_layout.addWidget(QLabel("Font Size:"))
        self.font_size_combo = QComboBox()
        self.font_size_combo.addItems(["10", "11", "12", "14"])
        self.font_size_combo.setCurrentText("11")
        size_layout.addWidget(self.font_size_combo)
        size_widget = QWidget()
        size_widget.setLayout(size_layout)
        form_layout.addRow(size_widget)
        
        # Line spacing
        spacing_layout = QHBoxLayout()
        spacing_layout.addWidget(QLabel("Line Spacing:"))
        self.spacing_combo = QComboBox()
        self.spacing_combo.addItems(["Single", "1.15", "1.5", "Double"])
        self.spacing_combo.setCurrentText("Single")
        spacing_layout.addWidget(self.spacing_combo)
        spacing_widget = QWidget()
        spacing_widget.setLayout(spacing_layout)
        form_layout.addRow(spacing_widget)
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        # Buttons
        button_layout = QHBoxLayout()
        
        generate_btn = QPushButton("Generate & Save")
        generate_btn.clicked.connect(self.generate_cover_letter)
        button_layout.addWidget(generate_btn)
        
        clear_btn = QPushButton("Clear All")
        clear_btn.clicked.connect(self.clear_fields)
        button_layout.addWidget(clear_btn)
        
        layout.addLayout(button_layout)
        
        return panel
    
    def create_preview_panel(self):
        panel = QFrame()
        panel.setFrameStyle(QFrame.StyledPanel)
        layout = QVBoxLayout(panel)
        
        # Title
        title = QLabel("Preview")
        title.setFont(QFont("Arial", 16, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)
        
        # Preview text area
        self.preview_text = QTextEdit()
        self.preview_text.setFont(QFont("Times New Roman", 11))
        layout.addWidget(self.preview_text)
        
        # Edit button
        edit_btn = QPushButton("Edit Preview")
        edit_btn.clicked.connect(self.enable_editing)
        layout.addWidget(edit_btn)
        
        return panel
    
    def load_templates(self):
        return {
            "Professional": """
{applicant_name}
{applicant_address}
{applicant_phone}
{applicant_email}

{date}

{hiring_manager}
{company_name}
{company_address}

Dear {hiring_manager},

I am writing to express my strong interest in the {job_title} position at {company_name}. With my background in {experience} and expertise in {skills}, I am confident that I would be a valuable addition to your team.

In my previous roles, I have developed strong skills in {skills} and gained valuable experience in {experience}. I am particularly drawn to {company_name} because of your reputation for innovation and excellence in the industry.

I would welcome the opportunity to discuss how my skills and experience can contribute to {company_name}'s continued success. Thank you for considering my application.

Sincerely,
{applicant_name}
""",
            
            "Creative": """
{applicant_name}
{applicant_address}
{applicant_phone} | {applicant_email}

{date}

Dear {hiring_manager},

Your {job_title} position at {company_name} caught my attention immediately! As someone passionate about {skills}, I'm excited about the possibility of bringing my creative energy and {experience} to your dynamic team.

What sets me apart:
• Expertise in {skills}
• Proven track record in {experience}
• Enthusiasm for innovative solutions

{company_name} stands out to me as a company that values creativity and forward-thinking approaches. I'm eager to contribute to your mission and help drive exciting projects forward.

I'd love to discuss how my unique perspective and skills can benefit {company_name}. Looking forward to hearing from you!

Best regards,
{applicant_name}
""",
            
            "Technical": """
{applicant_name}
{applicant_address}
{applicant_phone} | {applicant_email}

{date}

{hiring_manager}
{company_name}
{company_address}

Subject: Application for {job_title} Position

Dear {hiring_manager},

I am submitting my application for the {job_title} role at {company_name}. My technical background includes {experience} and proficiency in {skills}.

Technical Qualifications:
- {skills}
- {experience}

I am impressed by {company_name}'s technical innovations and would be excited to contribute to your engineering team. My experience aligns well with your requirements, and I am confident in my ability to deliver high-quality solutions.

I would appreciate the opportunity to discuss how my technical expertise can support {company_name}'s objectives.

Thank you for your consideration.

Best regards,
{applicant_name}
"""
        }
    
    def add_skill(self):
        skill = self.skill_input.text().strip()
        if skill and skill not in self.skills_list:
            self.skills_list.append(skill)
            self.skills_display.addItem(skill)
            self.skill_input.clear()
            self.update_preview()
    
    def remove_skill(self):
        current_row = self.skills_display.currentRow()
        if current_row >= 0:
            removed_skill = self.skills_display.takeItem(current_row)
            if removed_skill:
                self.skills_list.remove(removed_skill.text())
                self.update_preview()
    
    def format_skills(self):
        if not self.skills_list:
            return ""
        if len(self.skills_list) == 1:
            return self.skills_list[0]
        elif len(self.skills_list) == 2:
            return f"{self.skills_list[0]} and {self.skills_list[1]}"
        else:
            return ", ".join(self.skills_list[:-1]) + f", and {self.skills_list[-1]}"
    
    def get_field_value(self, field_key):
        if field_key == "skills":
            return self.format_skills()
        widget = self.fields[field_key]
        if isinstance(widget, QTextEdit):
            return widget.toPlainText()
        return widget.text()
    
    def update_preview(self):
        template_name = self.template_combo.currentText()
        template = self.templates[template_name]
        
        values = {}
        for field_key in self.fields:
            values[field_key] = self.get_field_value(field_key)
        values["skills"] = self.get_field_value("skills")
        
        try:
            preview = template.format(**values)
            self.preview_text.setPlainText(preview)
        except KeyError:
            self.preview_text.setPlainText(template)
    
    def enable_editing(self):
        self.preview_text.setReadOnly(False)
        self.preview_text.setStyleSheet("background-color: #f0f8ff;")
        QMessageBox.information(self, "Edit Mode", "You can now edit the preview directly.")
    
    def clear_fields(self):
        for field_key, widget in self.fields.items():
            if isinstance(widget, QTextEdit):
                widget.clear()
            else:
                widget.clear()
                if field_key == "date":
                    widget.setText(datetime.now().strftime("%B %d, %Y"))
        
        self.skills_list.clear()
        self.skills_display.clear()
        self.skill_input.clear()
        self.update_preview()
    
    def generate_cover_letter(self):
        content = self.preview_text.toPlainText()
        
        if not content.strip():
            QMessageBox.warning(self, "Warning", "Please fill in the required fields first.")
            return
        
        filename, _ = QFileDialog.getSaveFileName(
            self, 
            "Save Cover Letter", 
            f"Cover_Letter_{self.get_field_value('company_name') or 'Document'}.docx",
            "Word Documents (*.docx)"
        )
        
        if filename:
            try:
                from docx.shared import Pt
                from docx.enum.text import WD_LINE_SPACING
                
                doc = Document()
                
                # Set margins
                sections = doc.sections
                for section in sections:
                    section.top_margin = Inches(1)
                    section.bottom_margin = Inches(1)
                    section.left_margin = Inches(1)
                    section.right_margin = Inches(1)
                
                # Get formatting settings
                font_name = self.font_combo.currentText()
                font_size = int(self.font_size_combo.currentText())
                line_spacing = self.spacing_combo.currentText()
                
                # Set line spacing value
                spacing_map = {
                    "Single": WD_LINE_SPACING.SINGLE,
                    "1.15": WD_LINE_SPACING.ONE_POINT_FIVE,
                    "1.5": WD_LINE_SPACING.ONE_POINT_FIVE,
                    "Double": WD_LINE_SPACING.DOUBLE
                }
                
                # Add content with formatting
                paragraphs = content.split('\n')
                for paragraph_text in paragraphs:
                    p = doc.add_paragraph(paragraph_text)
                    
                    # Apply formatting
                    for run in p.runs:
                        run.font.name = font_name
                        run.font.size = Pt(font_size)
                    
                    # Set paragraph formatting
                    p_format = p.paragraph_format
                    if line_spacing in spacing_map:
                        p_format.line_spacing_rule = spacing_map[line_spacing]
                    elif line_spacing == "1.15":
                        p_format.line_spacing = 1.15
                    
                    # Add spacing after paragraphs
                    if paragraph_text.strip():
                        p_format.space_after = Pt(6)
                
                doc.save(filename)
                QMessageBox.information(self, "Success", f"Cover letter saved successfully as:\n{filename}")
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Failed to save document:\n{str(e)}")

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    
    window = CoverLetterGenerator()
    window.show()
    
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()
    
    def format_skills(self):
        if not self.skills_list:
            return ""
        if len(self.skills_list) == 1:
            return self.skills_list[0]
        elif len(self.skills_list) == 2:
            return f"{self.skills_list[0]} and {self.skills_list[1]}"
        else:
            return ", ".join(self.skills_list[:-1]) + f", and {self.skills_list[-1]}"
    
    def get_field_value(self, field_key):
        if field_key == "skills":
            return self.format_skills()
        widget = self.fields[field_key]
        if isinstance(widget, QTextEdit):
            return widget.toPlainText()
        return widget.text()
    
    def update_preview(self):
        template_name = self.template_combo.currentText()
        template = self.templates[template_name]
        
        # Get all field values
        values = {}
        for field_key in self.fields:
            values[field_key] = self.get_field_value(field_key)
        values["skills"] = self.get_field_value("skills")
        
        # Replace placeholders
        try:
            preview = template.format(**values)
            self.preview_text.setPlainText(preview)
        except KeyError:
            # If some fields are empty, show template with placeholders
            self.preview_text.setPlainText(template)
    
    def enable_editing(self):
        self.preview_text.setReadOnly(False)
        self.preview_text.setStyleSheet("background-color: #f0f8ff;")
        QMessageBox.information(self, "Edit Mode", "You can now edit the preview directly. Changes will be saved when you generate the document.")
    
    def clear_fields(self):
        for field_key, widget in self.fields.items():
            if isinstance(widget, QTextEdit):
                widget.clear()
            else:
                widget.clear()
                if field_key == "date":
                    widget.setText(datetime.now().strftime("%B %d, %Y"))
        
        # Clear skills
        self.skills_list.clear()
        self.skills_display.clear()
        self.skill_input.clear()
        
        self.update_preview()
    
    def generate_cover_letter(self):
        # Get the current preview text (which may have been edited)
        content = self.preview_text.toPlainText()
        
        if not content.strip():
            QMessageBox.warning(self, "Warning", "Please fill in the required fields first.")
            return
        
        # Save as Word document
        filename, _ = QFileDialog.getSaveFileName(
            self, 
            "Save Cover Letter", 
            f"Cover_Letter_{self.get_field_value('company_name') or 'Document'}.docx",
            "Word Documents (*.docx)"
        )
        
        if filename:
            try:
                doc = Document()
                
                # Set margins
                sections = doc.sections
                for section in sections:
                    section.top_margin = Inches(1)
                    section.bottom_margin = Inches(1)
                    section.left_margin = Inches(1)
                    section.right_margin = Inches(1)
                
                # Add content
                paragraphs = content.split('\n')
                for paragraph in paragraphs:
                    p = doc.add_paragraph(paragraph)
                    if paragraph.strip():
                        p.style.font.name = 'Times New Roman'
                        p.style.font.size = Inches(0.12)
                
                doc.save(filename)
                QMessageBox.information(self, "Success", f"Cover letter saved successfully as:\n{filename}")
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Failed to save document:\n{str(e)}")

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')  # Modern look
    
    window = CoverLetterGenerator()
    window.show()
    
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()
    
    def format_skills(self):
        if not self.skills_list:
            return ""
        if len(self.skills_list) == 1:
            return self.skills_list[0]
        elif len(self.skills_list) == 2:
            return f"{self.skills_list[0]} and {self.skills_list[1]}"
        else:
            return ", ".join(self.skills_list[:-1]) + f", and {self.skills_list[-1]}"
    
    def get_field_value(self, field_key):
        if field_key == "skills":
            return self.format_skills()
        widget = self.fields[field_key]
        if isinstance(widget, QTextEdit):
            return widget.toPlainText()
        return widget.text()
    
    def update_preview(self):
        template_name = self.template_combo.currentText()
        template = self.templates[template_name]
        
        # Get all field values
        values = {}
        for field_key in self.fields:
            values[field_key] = self.get_field_value(field_key)
        
        # Replace placeholders
        try:
            preview = template.format(**values)
            self.preview_text.setPlainText(preview)
        except KeyError:
            # If some fields are empty, show template with placeholders
            self.preview_text.setPlainText(template)
    
    def enable_editing(self):
        self.preview_text.setReadOnly(False)
        self.preview_text.setStyleSheet("background-color: #f0f8ff;")
        QMessageBox.information(self, "Edit Mode", "You can now edit the preview directly. Changes will be saved when you generate the document.")
    
    def clear_fields(self):
        for field_key, widget in self.fields.items():
            if isinstance(widget, QTextEdit):
                widget.clear()
            else:
                widget.clear()
                if field_key == "date":
                    widget.setText(datetime.now().strftime("%B %d, %Y"))
        
        # Clear skills
        self.skills_list.clear()
        self.skills_display.clear()
        self.skill_input.clear()
        
        self.update_preview()
    
    def generate_cover_letter(self):
        # Get the current preview text (which may have been edited)
        content = self.preview_text.toPlainText()
        
        if not content.strip():
            QMessageBox.warning(self, "Warning", "Please fill in the required fields first.")
            return
        
        # Save as Word document
        filename, _ = QFileDialog.getSaveFileName(
            self, 
            "Save Cover Letter", 
            f"Cover_Letter_{self.get_field_value('company_name') or 'Document'}.docx",
            "Word Documents (*.docx)"
        )
        
        if filename:
            try:
                doc = Document()
                
                # Set margins
                sections = doc.sections
                for section in sections:
                    section.top_margin = Inches(1)
                    section.bottom_margin = Inches(1)
                    section.left_margin = Inches(1)
                    section.right_margin = Inches(1)
                
                # Add content
                paragraphs = content.split('\n')
                for paragraph in paragraphs:
                    p = doc.add_paragraph(paragraph)
                    if paragraph.strip():
                        p.style.font.name = 'Times New Roman'
                        p.style.font.size = Inches(0.12)
                
                doc.save(filename)
                QMessageBox.information(self, "Success", f"Cover letter saved successfully as:\n{filename}")
                
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Failed to save document:\n{str(e)}")

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')  # Modern look
    
    window = CoverLetterGenerator()
    window.show()
    
    sys.exit(app.exec_())

if __name__ == "__main__":
    main()