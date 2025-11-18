from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import List
import httpx
import asyncio
import io
import zipfile
import tempfile
import gc
import logging
import threading
import time
import os
import base64
import re
from PIL import Image
from pptx import Presentation
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = FastAPI(title="SlideShare Converter API")

# CORS configuration
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Global list to track temporary files and buffers for cleanup
cleanup_queue = []
cleanup_lock = threading.Lock()


def cleanup_resources():
    """Background cleanup of temporary resources"""
    while True:
        try:
            with cleanup_lock:
                current_time = time.time()
                items_to_remove = []
                
                for item in cleanup_queue:
                    # Clean up items older than 5 minutes
                    if current_time - item['created'] > 300:
                        try:
                            if item['type'] == 'file' and os.path.exists(item['path']):
                                os.unlink(item['path'])
                                logger.info(f"Cleaned up temporary file: {item['path']}")
                            elif item['type'] == 'buffer':
                                if hasattr(item['buffer'], 'close'):
                                    item['buffer'].close()
                                logger.info("Cleaned up buffer")
                        except Exception as e:
                            logger.error(f"Error cleaning up {item['type']}: {e}")
                        finally:
                            items_to_remove.append(item)
                
                # Remove cleaned items from queue
                for item in items_to_remove:
                    cleanup_queue.remove(item)
            
            # Force garbage collection
            if items_to_remove:
                gc.collect()
                
            time.sleep(600)  # Check every 10 minutes
            
        except Exception as e:
            logger.error(f"Cleanup thread error: {e}")
            time.sleep(600)


# Start cleanup thread
cleanup_thread = threading.Thread(target=cleanup_resources, daemon=True)
cleanup_thread.start()


def schedule_cleanup(resource_type, path=None, buffer=None):
    """Schedule a resource for cleanup"""
    with cleanup_lock:
        cleanup_queue.append({
            'type': resource_type,
            'path': path,
            'buffer': buffer,
            'created': time.time()
        })


async def download_image(client: httpx.AsyncClient, url: str):
    """Download image from URL or process base64 data URL and return PIL Image object"""
    try:
        # Check if it's a data URL (base64)
        if url.startswith('data:'):
            import base64
            import re
            
            # Extract base64 data
            match = re.match(r'data:image/[^;]+;base64,(.+)', url)
            if match:
                base64_data = match.group(1)
                image_data = base64.b64decode(base64_data)
                image = Image.open(io.BytesIO(image_data))
                return image, image_data
            else:
                raise Exception("Invalid data URL format")
        else:
            # Regular URL - download it
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
            }
            response = await client.get(url, headers=headers, timeout=30.0)
            response.raise_for_status()
            
            # Convert to PIL Image
            image = Image.open(io.BytesIO(response.content))
            return image, response.content
    except Exception as e:
        logger.error(f"Failed to process image {url[:100]}...: {str(e)}")
        raise


async def download_all_images(urls: List[str]):
    """Download all images in parallel"""
    async with httpx.AsyncClient() as client:
        tasks = [download_image(client, url) for url in urls]
        results = await asyncio.gather(*tasks, return_exceptions=True)
        
        # Filter out exceptions and return successful downloads
        images = []
        for i, result in enumerate(results):
            if isinstance(result, Exception):
                logger.error(f"Failed to download image {i+1}: {str(result)}")
                images.append(None)
            else:
                images.append(result)
        
        return images


async def create_pdf_from_images(image_urls, title):
    """Create PDF from list of image URLs"""
    pdf_buffer = io.BytesIO()
    
    try:
        # Download all images in parallel
        logger.info(f"Downloading {len(image_urls)} images in parallel...")
        downloaded_images = await download_all_images(image_urls)
        
        # Filter out failed downloads
        valid_images = [(i, img) for i, img in enumerate(downloaded_images) if img is not None]
        
        if not valid_images:
            raise Exception("No images could be downloaded")
        
        # Get dimensions from first valid image
        first_image, _ = valid_images[0][1]
        width, height = first_image.size
        
        # Create PDF with custom page size
        c = canvas.Canvas(pdf_buffer, pagesize=(width, height))
        
        for idx, (original_idx, (image, image_data)) in enumerate(valid_images):
            logger.info(f"Processing image {idx+1}/{len(valid_images)}")
            
            try:
                # Convert PIL Image to in-memory buffer
                img_buffer = io.BytesIO()
                image.save(img_buffer, format='JPEG')
                img_buffer.seek(0)
                
                # Use ImageReader for in-memory image processing
                img_reader = ImageReader(img_buffer)
                
                # Add image to PDF directly from memory
                c.drawImage(img_reader, 0, 0, width=width, height=height)
                
                if idx < len(valid_images) - 1:  # Don't add page after last image
                    c.showPage()
                    
            except Exception as e:
                logger.error(f"Failed to process image {idx+1}: {str(e)}")
                continue
        
        c.save()
        pdf_buffer.seek(0)
        return pdf_buffer
        
    except Exception as e:
        logger.error(f"PDF creation failed: {str(e)}")
        raise


async def create_ppt_from_images(image_urls, title):
    """Create PowerPoint from list of image URLs with actual image dimensions (no borders)"""
    try:
        # Download all images in parallel
        logger.info(f"Downloading {len(image_urls)} images in parallel...")
        downloaded_images = await download_all_images(image_urls)
        
        # Filter out failed downloads
        valid_images = [(i, img) for i, img in enumerate(downloaded_images) if img is not None]
        
        if not valid_images:
            raise Exception("No images could be downloaded")
        
        # Get dimensions from first valid image
        first_image, _ = valid_images[0][1]
        img_width, img_height = first_image.size
        
        # Create a new presentation
        prs = Presentation()
        
        # Set slide size to match the first image (all slides will use this size)
        # Convert pixels to EMUs (English Metric Units)
        # 1 inch = 914400 EMUs, assuming 96 DPI: 1 pixel = 9525 EMUs
        slide_width_emu = img_width * 9525
        slide_height_emu = img_height * 9525
        
        # Set presentation slide dimensions
        prs.slide_width = slide_width_emu
        prs.slide_height = slide_height_emu
        
        for idx, (original_idx, (image, _)) in enumerate(valid_images):
            logger.info(f"Processing slide {idx+1}/{len(valid_images)}")
            
            try:
                
                # Add slide with blank layout
                try:
                    # Try blank layout first (index 6)
                    slide_layout = prs.slide_layouts[6]
                except (IndexError, AttributeError):
                    try:
                        # Fallback to first available layout
                        slide_layout = prs.slide_layouts[0]
                    except (IndexError, AttributeError):
                        logger.warning("Using default slide layout")
                        slide_layout = prs.slide_layouts[0] if len(prs.slide_layouts) > 0 else None
                        if slide_layout is None:
                            logger.error("No slide layouts available")
                            continue
                
                slide = prs.slides.add_slide(slide_layout)
                
                # Remove any existing content/placeholders from the slide
                shapes_to_remove = list(slide.shapes)
                for shape in shapes_to_remove:
                    try:
                        sp = shape._element
                        sp.getparent().remove(sp)
                    except:
                        pass  # Ignore removal errors
                
                # Resize image to match slide dimensions if needed
                current_width, current_height = image.size
                if current_width != img_width or current_height != img_height:
                    # Resize image to match the slide size
                    image = image.resize((img_width, img_height), Image.Resampling.LANCZOS)
                
                # Save image to in-memory buffer
                img_buffer = io.BytesIO()
                image.save(img_buffer, format='JPEG', quality=95)
                img_buffer.seek(0)
                
                # Add image to slide directly from memory (python-pptx supports BytesIO)
                slide.shapes.add_picture(
                    img_buffer,
                    0,  # left = 0 (no left margin)
                    0,  # top = 0 (no top margin)
                    width=slide_width_emu,   # full slide width
                    height=slide_height_emu  # full slide height
                )
                    
            except Exception as e:
                logger.error(f"Failed to process slide {idx+1}: {str(e)}")
                continue
        
        # Save to buffer
        ppt_buffer = io.BytesIO()
        prs.save(ppt_buffer)
        ppt_buffer.seek(0)
        return ppt_buffer
        
    except Exception as e:
        logger.error(f"PPT creation failed: {str(e)}")
        raise


async def create_zip_from_images(image_urls, title):
    """Create ZIP file from list of image URLs"""
    try:
        # Download all images in parallel
        logger.info(f"Downloading {len(image_urls)} images in parallel...")
        downloaded_images = await download_all_images(image_urls)
        
        zip_buffer = io.BytesIO()
        
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for i, result in enumerate(downloaded_images):
                if result is None:
                    logger.warning(f"Skipping image {i+1} (download failed)")
                    continue
                
                logger.info(f"Processing image {i+1}/{len(downloaded_images)}")
                
                try:
                    image, image_data = result
                    
                    # Save image with proper filename
                    filename = f"slide_{str(i+1).zfill(3)}.jpg"
                    
                    # Convert to JPEG if needed
                    if image.mode in ('RGBA', 'LA'):
                        # Convert RGBA to RGB
                        rgb_image = Image.new('RGB', image.size, (255, 255, 255))
                        rgb_image.paste(image, mask=image.split()[-1] if image.mode == 'RGBA' else None)
                        image = rgb_image
                    
                    # Save to buffer
                    img_buffer = io.BytesIO()
                    image.save(img_buffer, 'JPEG', quality=95)
                    img_buffer.seek(0)
                    
                    # Add to ZIP
                    zip_file.writestr(filename, img_buffer.getvalue())
                    
                except Exception as e:
                    logger.error(f"Failed to add image {i+1} to ZIP: {str(e)}")
                    continue
        
        zip_buffer.seek(0)
        return zip_buffer
        
    except Exception as e:
        logger.error(f"ZIP creation failed: {str(e)}")
        raise


# Request model
class ConversionRequest(BaseModel):
    images: List[str]
    title: str = "Presentation"
    format: str = "pdf"


@app.post("/convert")
async def convert(request: ConversionRequest):
    """Convert images to specified format"""
    try:
        images = request.images
        title = request.title
        format_type = request.format.lower()
        
        if not images:
            raise HTTPException(status_code=400, detail="No images provided")
        
        if format_type not in ['pdf', 'ppt', 'zip']:
            raise HTTPException(status_code=400, detail="Invalid format. Must be pdf, ppt, or zip")
        
        logger.info(f"Converting {len(images)} images to {format_type}")
        
        # Create appropriate file
        file_buffer = None
        if format_type == 'pdf':
            file_buffer = await create_pdf_from_images(images, title)
            mimetype = 'application/pdf'
            filename = f"{title}.pdf"
            
        elif format_type == 'ppt':
            file_buffer = await create_ppt_from_images(images, title)
            mimetype = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
            filename = f"{title}.pptx"
            
        elif format_type == 'zip':
            file_buffer = await create_zip_from_images(images, title)
            mimetype = 'application/zip'
            filename = f"{title}.zip"
        
        # Schedule buffer cleanup
        if file_buffer:
            schedule_cleanup('buffer', buffer=file_buffer)
        
        # Return file as streaming response
        return StreamingResponse(
            file_buffer,
            media_type=mimetype,
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"'
            }
        )
        
    except Exception as e:
        logger.error(f"Conversion error: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Conversion failed: {str(e)}")


@app.get("/health")
async def health():
    """Health check endpoint"""
    return {"status": "healthy", "service": "slidesdown-converter"}


@app.get("/")
async def root():
    """Root endpoint"""
    return {
        "service": "SlideShare Converter API",
        "version": "1.0.0",
        "endpoints": {
            "convert": "/convert",
            "health": "/health"
        }
    }


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=5000)
