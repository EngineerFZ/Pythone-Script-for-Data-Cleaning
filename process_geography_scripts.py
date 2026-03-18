import os
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt

def fix_rtl_alignment(doc):
    """Force RTL alignment for all content including English numbers"""
    for paragraph in doc.paragraphs:
        paragraph.paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        if paragraph.style.name.startswith(('List', 'Heading')):
            paragraph.paragraph_format.left_indent = Pt(0)
            paragraph.paragraph_format.right_indent = Pt(36)
            tab_stops = paragraph.paragraph_format.tab_stops
            tab_stops.add_tab_stop(Pt(36), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)

def process_script(input_path, output_path):
    """Process a single script file"""
    try:
        doc = Document(input_path)
        new_doc = Document()
        
        # Skip first page
        start_adding = False
        seen_content = set()
        
        for paragraph in doc.paragraphs:
            if not start_adding:
                if paragraph.text.strip():
                    start_adding = True
                    continue
            
            if start_adding and paragraph.text.strip() and paragraph.text not in seen_content:
                seen_content.add(paragraph.text)
                new_para = new_doc.add_paragraph(style=paragraph.style)
                for run in paragraph.runs:
                    new_run = new_para.add_run(run.text)
                    # Preserve formatting
                    new_run.bold = run.bold
                    new_run.italic = run.italic
                    new_run.font.name = run.font.name
                    new_run.font.rtl = True
        
        fix_rtl_alignment(new_doc)
        new_doc.save(output_path)
        return True
    except Exception as e:
        print(f"Error processing {input_path}: {str(e)}")
        return False

def process_all_episodes():
    base_path = r"C:\Users\Salma.Faiz\Moby Media FZ LLC\Lapis - Project Execution_EDU\30. Content\09. Geography\02. Phase 02\01. Geography_G10"
    output_root = os.path.join(base_path, "Dari Scripts")
    
    # Create output directory if it doesn't exist
    os.makedirs(output_root, exist_ok=True)
    
    # Process all episode folders (01-70)
    for episode_num in range(1, 100):
        folder_name = f"{episode_num:02d}_Geography_G10E{episode_num:02d}"
        scripts_folder = os.path.join(base_path, folder_name, f"06_Scripts_GeoG10E{episode_num:02d}")

        
        if not os.path.exists(scripts_folder):
            continue
            
        print(f"\nProcessing Episode {episode_num}...")
        
        # Process all Da_Script files in the folder
        for filename in os.listdir(scripts_folder):
            if filename.startswith("Da") and filename.lower().endswith('.docx'):
                input_file = os.path.join(scripts_folder, filename)
                output_file = os.path.join(output_root, filename)
                
                if process_script(input_file, output_file):
                    print(f"✅ {filename} has been saved")
                else:
                    print(f"❌ Failed to process {filename}")
    
    print("\nAll episodes processed successfully!")

if __name__ == "__main__":
    try:
        from docx import Document
    except ImportError:
        import subprocess
        subprocess.run(['pip', 'install', 'python-docx'], check=True)
    
    process_all_episodes()