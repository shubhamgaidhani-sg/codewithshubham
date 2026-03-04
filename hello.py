from pptx import Presentation
import json
import re

ppt_path = r"D:\GenAI\Testing.pptx"
prs = Presentation(ppt_path)

def clean_text(text):
    if not text:
        return ""
    text = text.replace('\u200b', '')
    text = text.replace('\xa0', ' ')
    text = text.replace('\x0b', ' ')
    text = re.sub(r'\s+', ' ', text)
    return text.strip()

important_data = {
    "tables": [],
    "bullets": []
}

for slide in prs.slides:
    for shape in slide.shapes:

        # ✅ Extract Tables Only
        if shape.has_table:
            table = shape.table
            table_data = []

            for row in table.rows:
                row_data = [clean_text(cell.text) for cell in row.cells]
                table_data.append(row_data)

            important_data["tables"].append(table_data)

        # ✅ Extract Only Bullet Points (ignore titles)
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                text = clean_text(paragraph.text)

                # Keep only bullet-style content
                if paragraph.level > 0 and text:
                    important_data["bullets"].append(text)

                # OR keep long meaningful sentences
                elif text and len(text.split()) > 6:
                    if not text.isupper():  # remove headings like THANK YOU
                        important_data["bullets"].append(text)

# Save cleaned JSON
with open("ppt_cleaned_data.json", "w", encoding="utf-8") as f:
    json.dump(important_data, f, indent=4)

print("Cleaned Important Data Extracted ✅")