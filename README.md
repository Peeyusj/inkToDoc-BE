# InkToDoc Backend

Backend API for InkToDoc - an AI-powered handwriting OCR service that converts handwritten notes to editable Word documents.

## Overview

This service uses the [Chandra OCR](https://github.com/chandra-ai/chandra) model to recognize handwritten text from images and converts the output to formatted `.docx` files. Built with FastAPI and deployed on [Modal](https://modal.com) with GPU acceleration.

## Tech Stack

- **Framework:** FastAPI
- **OCR Model:** Chandra OCR
- **Infrastructure:** Modal (A10G GPU)
- **Output:** python-docx

## API Endpoints

| Endpoint | Method | Description |
|----------|--------|-------------|
| `/start-batch-conversion` | POST | Upload images (max 3), returns `call_id` |
| `/check-status/{call_id}` | GET | Poll processing status |
| `/download-combined/{call_id}` | GET | Download converted `.docx` file |

## Limitations

- Maximum 3 images per request
- Supports common image formats (PNG, JPG)