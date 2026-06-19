import os
from tkinter import BOTH, Button, Label
from tkinterdnd2 import TkinterDnD, DND_FILES
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_exhibit_doc(folder):
    images = [f for f in os.listdir(folder)
              if f.lower().endswith((".jpg", ".jpeg", ".png"))]

    images.sort()

    if not images:
        print("No images found")
        return

    doc = Document()

    for i, img in enumerate(images):
        # HEADER
        p = doc.add_paragraph("New South Wales Police Force")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        p2 = doc.add_paragraph(f"Exhibit Photograph {i+1}")
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # IMAGE (auto-scaled correctly, no distortion)
        doc.add_picture(os.path.join(folder, img), width=Inches(6))

        # TABLE
        table = doc.add_table(rows=4, cols=4)
        table.style = 'Table Grid'

        table.rows[0].cells[0].text = 'Date:'
        table.rows[0].cells[2].text = 'Time:'

        table.rows[1].cells[0].text = 'Photographer:'
        table.rows[1].cells[1].merge(table.rows[1].cells[3])

        table.rows[2].cells[0].text = 'Subject:'
        table.rows[2].cells[1].merge(table.rows[2].cells[3])

        table.rows[3].cells[0].text = 'Description:'
        table.rows[3].cells[1].merge(table.rows[3].cells[3])

        if i < len(images) - 1:
            doc.add_page_break()

    output = os.path.join(folder, "Exhibit_Output.docx")
    doc.save(output)
    print(f"Created: {output}")

def drop(event):
    folder = event.data.strip("{}")
    create_exhibit_doc(folder)

app = TkinterDnD.Tk()
app.title("NSWPF Exhibit Generator")
app.geometry("400x200")

label = Label(app, text="Drag & Drop Photo Folder Here", font=("Arial", 12))
label.pack(pady=40)

button = Button(app, text="Or Click and Select Folder",
                command=lambda: print("Use drag & drop"))
button.pack()

app.drop_target_register(DND_FILES)
app.dnd_bind('<<Drop>>', drop)

app.mainloop()
