import modal
from fastapi import FastAPI, UploadFile, File, HTTPException, Response
from fastapi.middleware.cors import CORSMiddleware
import io
import re

app = modal.App("chandra-ocr-api")

def download_model():
    from chandra.model import InferenceManager
    # This downloads/caches the model during build
    InferenceManager(method="hf")

image = (
    modal.Image.debian_slim(python_version="3.11")
    .pip_install(
        "chandra-ocr",
        "fastapi",
        "python-multipart",
        "pillow",
        "python-docx",
        "torch",
        "transformers",
        "accelerate",
    )
    .run_function(download_model)
)


@app.cls(
    image=image,
    gpu="A10G",
    timeout=600,
    scaledown_window=300,
    container_idle_timeout=300
)
class ChandraModel:
    @modal.enter()
    def load_model(self):
        from chandra.model import InferenceManager
        self.manager = InferenceManager(method="hf")
        print("✅ Model loaded successfully!")
    
    @modal.method()
    def process_images_batch(self, images_bytes_list: list[bytes]) -> list[str]:
        from chandra.model.schema import BatchInputItem
        from PIL import Image as PILImage
        import io
        
        results = []
        for idx, image_bytes in enumerate(images_bytes_list):
            print(f"📄 Processing image {idx + 1}/{len(images_bytes_list)}")
            image = PILImage.open(io.BytesIO(image_bytes))
            batch = [BatchInputItem(image=image, prompt_type="ocr_layout")]
            result = self.manager.generate(batch)[0]
            
            print(f"📝 Markdown for image {idx + 1}:")
            print("=" * 50)
            print(result.markdown)
            print("=" * 50)
            
            results.append(result.markdown)
        
        return results


def clean_markdown(text: str) -> str:
    """Remove markdown syntax and convert to plain text"""
    # Convert LaTeX fractions
    text = re.sub(r'\$\\frac\{(\d+)\}\{(\d+)\}\$', r'\1/\2', text)
    text = re.sub(r'\\frac\{(\d+)\}\{(\d+)\}', r'\1/\2', text)
    text = re.sub(r'\\times', '×', text)
    text = re.sub(r'\$([^$]+)\$', r'\1', text)
    
    # Remove bold/italic
    text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
    text = re.sub(r'__([^_]+)__', r'\1', text)
    text = re.sub(r'(?<![_*])\*([^*]+)\*(?![_*])', r'\1', text)
    text = re.sub(r'(?<![_*])_([^_]+)_(?![_*])', r'\1', text)
    
    # Convert escaped underscores
    text = re.sub(r'(\\_)+', lambda m: '_' * (len(m.group(0)) // 2), text)
    
    # Remove code backticks, links, images
    text = re.sub(r'`([^`]+)`', r'\1', text)
    text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
    text = re.sub(r'!\[([^\]]*)\]\([^)]+\)', r'\1', text)
    
    text = text.replace('\\', '')
    
    return text.strip()


def markdown_to_docx_combined(markdown_texts: list[str]) -> bytes:
    """Convert multiple markdown texts to a single DOCX - consecutive, no blank pages"""
    from docx import Document
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    
    doc = Document()
    
    is_first_content = True
    
    for page_idx, markdown_text in enumerate(markdown_texts):
        # Skip if markdown is empty or only whitespace
        if not markdown_text or not markdown_text.strip():
            print(f"⚠️ Skipping empty content from image {page_idx + 1}")
            continue
        
        lines = markdown_text.split('\n')
        
        # Check if there's any actual content
        has_content = any(line.strip() for line in lines)
        if not has_content:
            print(f"⚠️ Skipping image {page_idx + 1} - no actual content")
            continue
        
        # Add a small separator between different images (not a page break)
        if not is_first_content:
            # Add a subtle separator line
            separator = doc.add_paragraph()
            separator_run = separator.add_run("─" * 40)
            separator_run.font.size = Pt(8)
            separator_run.font.color.rgb = None  # Gray color
            separator.alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.add_paragraph()  # Small gap
        
        is_first_content = False
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
            
            # Handle headers
            if line.startswith('######'):
                doc.add_heading(clean_markdown(line[6:].strip()), level=6)
            elif line.startswith('#####'):
                doc.add_heading(clean_markdown(line[5:].strip()), level=5)
            elif line.startswith('####'):
                doc.add_heading(clean_markdown(line[4:].strip()), level=4)
            elif line.startswith('###'):
                doc.add_heading(clean_markdown(line[3:].strip()), level=3)
            elif line.startswith('##'):
                doc.add_heading(clean_markdown(line[2:].strip()), level=2)
            elif line.startswith('#'):
                doc.add_heading(clean_markdown(line[1:].strip()), level=1)
            
            # Handle bullet points
            elif line.startswith('- ') or line.startswith('* '):
                doc.add_paragraph(clean_markdown(line[2:]), style='List Bullet')
            
            # Handle numbered lists
            elif re.match(r'^\d+\.\s', line):
                text = re.sub(r'^\d+\.\s', '', line)
                doc.add_paragraph(clean_markdown(text), style='List Number')
            
            # Handle horizontal rules
            elif line in ['---', '***', '___']:
                p = doc.add_paragraph('─' * 50)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Regular paragraph
            else:
                p = doc.add_paragraph()
                run = p.add_run(clean_markdown(line))
                run.font.size = Pt(11)
                run.font.name = 'Calibri'
    
    # Save to bytes
    docx_buffer = io.BytesIO()
    doc.save(docx_buffer)
    docx_buffer.seek(0)
    return docx_buffer.getvalue()


@app.function(image=image)
@modal.asgi_app()
def fastapi_app():
    web_app = FastAPI()

    web_app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=False,
        allow_methods=["*"],
        allow_headers=["*"],
        expose_headers=["Content-Disposition"],
    )

    MAX_FILES = 3

    @web_app.post("/start-batch-conversion")
    async def start_batch_conversion(files: list[UploadFile] = File(...)):
        try:
            if len(files) > MAX_FILES:
                raise HTTPException(
                    status_code=400, 
                    detail=f"Maximum {MAX_FILES} files allowed."
                )
            
            print(f"📥 Received {len(files)} files")
            
            images_bytes = []
            filenames = []
            for file in files:
                image_bytes = await file.read()
                images_bytes.append(image_bytes)
                filenames.append(file.filename)
            
            model = ChandraModel()
            call = model.process_images_batch.spawn(images_bytes)
            
            return {
                "call_id": call.object_id,
                "filenames": filenames,
                "file_count": len(files),
                "status": "processing"
            }
        except HTTPException:
            raise
        except Exception as e:
            print(f"❌ Error: {e}")
            raise HTTPException(status_code=500, detail=str(e))

    @web_app.get("/check-status/{call_id}")
    async def check_status(call_id: str):
        try:
            function_call = modal.FunctionCall.from_id(call_id)
            try:
                function_call.get(timeout=0)
                return {"status": "completed", "ready": True}
            except TimeoutError:
                return {"status": "processing", "ready": False}
        except Exception as e:
            return {"status": "error", "error": str(e), "ready": False}

    @web_app.get("/download-combined/{call_id}")
    async def download_combined_result(call_id: str):
        try:
            function_call = modal.FunctionCall.from_id(call_id)
            markdown_results = function_call.get(timeout=60)
            
            # Filter out empty results
            non_empty_results = [md for md in markdown_results if md and md.strip()]
            print(f"📄 Creating combined DOCX from {len(non_empty_results)} non-empty pages")
            
            docx_bytes = markdown_to_docx_combined(markdown_results)
            
            return Response(
                content=docx_bytes,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                headers={"Content-Disposition": 'attachment; filename="converted_document.docx"'}
            )
            
        except Exception as e:
            print(f"❌ Error: {e}")
            raise HTTPException(status_code=500, detail=str(e))

    return web_app