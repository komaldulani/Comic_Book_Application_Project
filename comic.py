import os
import io
import streamlit as st

# 1. Basic Page Config (Fast render)
st.set_page_config(page_title="PDF to Technical PPT Generator", layout="centered")

st.title("📚 PDF to PowerPoint / Comic Handbook")
st.write("Upload a PDF document to extract key summaries and visual assets into a downloadable `.pptx` presentation.")

# 2. File Uploader Box (Always Visible)
uploaded_file = st.file_uploader("Choose a PDF file from your computer", type=["pdf"])

if uploaded_file is None:
    st.info("👆 Please drag and drop or upload a PDF file above to start.")
else:
    st.success(f"Selected File: {uploaded_file.name}")
    
    # 3. Action Button
    if st.button("🚀 Generate PowerPoint Presentation", type="primary"):
        with st.spinner("Importing AI libraries and processing PDF..."):
            try:
                # Heavy imports isolated inside button click
                import pymupdf
                from PIL import Image
                from pptx import Presentation
                from pptx.util import Inches, Pt
                from transformers import AutoTokenizer, AutoModelForSeq2SeqLM

                # Step A: Extract Text & Images
                os.makedirs("extracted_images", exist_ok=True)
                doc = pymupdf.open(stream=uploaded_file.read(), filetype="pdf")
                
                extracted_text = ""
                saved_image_paths = []

                for page_index in range(len(doc)):
                    page = doc[page_index]
                    extracted_text += page.get_text() + "\n"
                    
                    image_list = page.get_images(full=True)
                    for img_index, img_info in enumerate(image_list):
                        xref = img_info[0]
                        try:
                            pix = pymupdf.Pixmap(doc, xref)
                            if pix.n > 4:
                                pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                            
                            image_path = os.path.join("extracted_images", f"page_{page_index+1}_img_{img_index+1}.png")
                            pix.save(image_path)
                            saved_image_paths.append(image_path)
                        except Exception:
                            continue
                doc.close()

                # Step B: Summarize Text
                st.text("Generating AI Summary...")
                model_name = "sshleifer/distilbart-cnn-12-6"
                tokenizer = AutoTokenizer.from_pretrained(model_name)
                model = AutoModelForSeq2SeqLM.from_pretrained(model_name)

                sentences = extracted_text.split(". ")
                chunks = [" ".join(sentences[i:i + 15]) for i in range(0, len(sentences), 15)]
                
                summaries = []
                for chunk in chunks:
                    if len(chunk.strip()) > 20:
                        inputs = tokenizer(chunk, return_tensors="pt", max_length=1024, truncation=True)
                        summary_ids = model.generate(inputs["input_ids"], max_length=150, min_length=20, num_beams=2)
                        summaries.append(tokenizer.decode(summary_ids[0], skip_special_tokens=True))
                        
                summary_final = "\n\n".join(summaries) if summaries else extracted_text[:500]

                # Step C: Build Presentation
                prs = Presentation()
                
                # Title Slide
                slide = prs.slides.add_slide(prs.slide_layouts[0])
                slide.shapes.title.text = "Technical Handbook Summary"
                slide.placeholders[1].text = f"Generated from {uploaded_file.name}"

                # Summary Slide
                slide = prs.slides.add_slide(prs.slide_layouts[1])
                slide.shapes.title.text = "Extractive Key Points"
                tf = slide.placeholders[1].text_frame
                for idx, para in enumerate(summary_final.split("\n\n")):
                    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                    p.text = para
                    p.font.size = Pt(14)

                # Image Slides
                for img_path in saved_image_paths:
                    try:
                        slide = prs.slides.add_slide(prs.slide_layouts[6])
                        txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.8))
                        txBox.text_frame.paragraphs[0].text = f"Visual Asset: {os.path.basename(img_path)}"
                        slide.shapes.add_picture(img_path, Inches(1), Inches(1.2), width=Inches(8))
                    except Exception:
                        continue

                ppt_buffer = io.BytesIO()
                prs.save(ppt_buffer)
                ppt_buffer.seek(0)

                st.balloons()
                st.subheader("Summary Preview")
                st.write(summary_final)

                st.download_button(
                    label="📥 Download Presentation (.pptx)",
                    data=ppt_buffer,
                    file_name="generated_presentation.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

            except Exception as e:
                st.error(f"An error occurred during processing: {e}")



                