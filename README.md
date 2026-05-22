# Multi-Form Intelligent Document Parser using Google Gemini AI

An automated **Intelligent Document Processing (IDP)** pipeline built in Python that leverages the multimodal capabilities of the Google Gemini API to extract unstructured data from scanned forms and batch-serialize them seamlessly into structured Excel files.

Unlike traditional OCR solutions that rely on rigid, coordinate-based bounding boxes—which break if a document layout shifts by even a few pixels—this system utilizes context-aware visual LLM understanding to extract text, tables, and keys regardless of form alignment.

---

## 🔥 Features

* **Template-Aware Baselining (Few-Shot Context):** The engine processes a blank/empty form template first to dynamically map and catalog the expected data points. This anchors the model's structure constraints and maximizes data extraction accuracy.
* **Concurrent Batch Processing:** Supports folder-level execution. Drop multiple filled forms (images/PDFs) into the input directory and watch the pipeline parse them sequentially.
* **Deterministic Structured Data Output:** Instructs the multimodal model to yield precise JSON arrays matching the target variables, completely removing conversational fluff.
* **Automated Excel Serialization:** Utilizes `openpyxl` to clean, sanitize, and format the extracted values directly into sequential records in an Excel worksheet.

---

## ⚙️ Tech Stack

* **Core Language:** Python 3.10+
* **AI Engine:** Google Gemini API (`google-generativeai`)
* **Framework Concept:** Few-Shot Prompting / Automated Multimodal Document Layout Analysis
* **Data Automation:** OpenPyXL
* **File Management:** Python Native `os` and `glob` modules

---
**Result:**
<img width="1858" height="712" alt="Screenshot 2026-05-23 003028" src="https://github.com/user-attachments/assets/3dc96b67-2cda-4b59-93da-aadc7c4e3e9c" />


