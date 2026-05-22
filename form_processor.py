#!/usr/bin/env python3

import argparse
import json
import os
import sys
from pathlib import Path
from typing import List, Dict, Any, Optional

from google import genai
from PIL import Image
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


def setup_gemini(api_key: str) -> genai.Client:
    """Initialize Gemini API with the provided key."""
    return genai.Client(api_key=api_key)


def clean_json_response(response_text: str) -> str:
    """Remove markdown code fences from Gemini response."""
    response_text = response_text.strip()
    if response_text.startswith('```json'):
        response_text = response_text[7:]
    if response_text.startswith('```'):
        response_text = response_text[3:]
    if response_text.endswith('```'):
        response_text = response_text[:-3]
    return response_text.strip()


def extract_fields_from_template(template_path: Path, client: genai.Client) -> List[str]:
    """Extract field names from a blank form image using Gemini."""
    print(f"Analyzing template image: {template_path}")
    
    try:
        image = Image.open(template_path)
        print(f"Successfully opened image: {image.size}")
    except Exception as e:
        print(f"Error opening template image {template_path}: {e}")
        return []
    
    prompt = """
    Analyze this blank form image and identify all form fields that can be filled in.
    Return a JSON array of field names in the order they appear on the form.
    Include fields like text boxes, checkboxes, signature areas, dates, etc.
    Be specific and use the exact labels shown on the form.
    
    Example response: ["Full Name", "Date of Birth", "Address", "Phone Number", "Signature"]
    """
    
    try:
        print("Sending request to Gemini...")
        response = client.models.generate_content(
            model='gemini-3-flash-preview',
            contents=[prompt, image]
        )
        print(f"Got response from Gemini: {len(response.text)} characters")
        print(f"Raw response: {response.text[:200]}...")
        
        cleaned_response = clean_json_response(response.text)
        print(f"Cleaned response: {cleaned_response[:200]}...")
        
        fields = json.loads(cleaned_response)
        
        if isinstance(fields, list):
            print(f"Found {len(fields)} fields from template")
            return [str(field) for field in fields]
        else:
            print("Template response was not a list")
            print(f"Response type: {type(fields)}")
            return []
            
    except json.JSONDecodeError as e:
        print(f"Failed to parse JSON from template response: {e}")
        print(f"Response text: {response.text}")
        return []
    except Exception as e:
        print(f"Error analyzing template: {e}")
        return []


def load_fields_from_config(config_path: Path) -> List[str]:
    """Load field names from a JSON config file."""
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            fields = json.load(f)
        
        if isinstance(fields, list):
            print(f"Loaded {len(fields)} fields from config")
            return [str(field) for field in fields]
        else:
            print("Config file must contain a JSON array")
            return []
            
    except Exception as e:
        print(f"Error loading config file {config_path}: {e}")
        return []


def merge_field_lists(template_fields: List[str], config_fields: List[str]) -> List[str]:
    """Merge two field lists, removing duplicates while preserving order."""
    seen = set()
    merged = []
    
    for field in template_fields + config_fields:
        if field not in seen:
            seen.add(field)
            merged.append(field)
    
    return merged


def extract_form_data(image_path: Path, field_names: List[str], client: genai.Client) -> Dict[str, Any]:
    """Extract data from a filled form image using Gemini."""
    try:
        image = Image.open(image_path)
    except Exception as e:
        print(f"Error opening form image {image_path}: {e}")
        return {field: None for field in field_names}
    
    fields_json = json.dumps(field_names, indent=2)
    
    prompt = f"""
    Extract the values from this filled form image for the following fields:
    {fields_json}
    
    Return a JSON object where keys are the field names and values are the extracted text.
    If a field is empty, unreadable, or not filled, use null as the value.
    Be accurate and only extract what is actually written in the form.
    
    Example response:
    {{
        "Full Name": "John Doe",
        "Date of Birth": "1990-01-15", 
        "Address": "123 Main St",
        "Phone Number": null,
        "Signature": null
    }}
    """
    
    try:
        response = client.models.generate_content(
            model='gemini-3-flash-preview',
            contents=[prompt, image]
        )
        cleaned_response = clean_json_response(response.text)
        extracted_data = json.loads(cleaned_response)
        
        # Ensure all fields are present in response
        result = {}
        for field in field_names:
            result[field] = extracted_data.get(field, None)
        
        return result
        
    except json.JSONDecodeError as e:
        print(f"Failed to parse JSON from form extraction: {e}")
        # Retry with stricter prompt
        try:
            strict_prompt = f"""
            Return ONLY a valid JSON object with these exact keys: {fields_json}
            Extract values from the form image. Use null for empty fields.
            Do not include any explanation or markdown formatting.
            """
            response = client.models.generate_content(
                model='gemini-3-flash-preview',
                contents=[strict_prompt, image]
            )
            extracted_data = json.loads(response.text)
            
            result = {}
            for field in field_names:
                result[field] = extracted_data.get(field, None)
            
            return result
            
        except Exception as retry_error:
            print(f"Retry failed for {image_path}: {retry_error}")
            return {field: None for field in field_names}
            
    except Exception as e:
        print(f"Error extracting data from {image_path}: {e}")
        return {field: None for field in field_names}


def create_excel_output(data_rows: List[Dict[str, Any]], field_names: List[str], output_path: Path) -> None:
    """Create Excel file with extracted form data."""
    try:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Extracted Data"
        
        # Set up headers
        headers = ["Filename"] + field_names
        for col_num, header in enumerate(headers, 1):
            cell = sheet.cell(row=1, column=col_num, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="E6E6FA", end_color="E6E6FA", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        
        # Add data rows
        for row_num, row_data in enumerate(data_rows, 2):
            sheet.cell(row=row_num, column=1, value=row_data["filename"])
            for col_num, field in enumerate(field_names, 2):
                sheet.cell(row=row_num, column=col_num, value=row_data["data"].get(field, None))
        
        # Auto-fit column widths
        for column in sheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            sheet.column_dimensions[column_letter].width = adjusted_width
        
        # Freeze header row and first column
        sheet.freeze_panes = "B2"
        
        # Save the workbook
        workbook.save(output_path)
        print(f"Excel file saved to: {output_path}")
        
    except Exception as e:
        print(f"Error creating Excel file: {e}")
        raise


def parse_arguments() -> argparse.Namespace:
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(
        description="Extract data from scanned form images using AI Vision",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
USAGE EXAMPLES:
  # Mode A - Blank form image only
  python form_processor.py --template blank_form.png --forms filled1.jpg filled2.jpg

  # Mode B - Config file only  
  python form_processor.py --fields config.json --forms filled1.jpg filled2.jpg

  # Mode A + B - Combined template and config
  python form_processor.py --template blank_form.png --fields config.json --forms filled1.jpg filled2.jpg --output results.xlsx
        """
    )
    
    parser.add_argument(
        "--template",
        type=Path,
        help="Path to blank form image for field extraction (Mode A)"
    )
    
    parser.add_argument(
        "--fields", 
        type=Path,
        help="Path to JSON config file with field names (Mode B)"
    )
    
    parser.add_argument(
        "--forms",
        type=Path,
        nargs="+",
        required=True,
        help="One or more filled form image paths to process"
    )
    
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("extracted_data.xlsx"),
        help="Output Excel filename (default: extracted_data.xlsx)"
    )
    
    parser.add_argument(
        "--api-key",
        type=str,
        help="Gemini API key (fallback: GEMINI_API_KEY environment variable)"
    )
    
    return parser.parse_args()


def validate_arguments(args: argparse.Namespace) -> Optional[str]:
    """Validate command line arguments."""
    if not args.template and not args.fields:
        return "Either --template or --fields (or both) must be specified"
    
    if args.template and not args.template.exists():
        return f"Template image not found: {args.template}"
    
    if args.fields and not args.fields.exists():
        return f"Config file not found: {args.fields}"
    
    for form_path in args.forms:
        if not form_path.exists():
            return f"Form image not found: {form_path}"
    
    return None


def main():
    """Main entry point."""
    args = parse_arguments()
    
    # Validate arguments
    validation_error = validate_arguments(args)
    if validation_error:
        print(f"Error: {validation_error}")
        print("\nUse --help for usage information")
        sys.exit(1)
    
    # Get API key
    api_key = args.api_key or os.environ.get("GEMINI_API_KEY")
    if not api_key:
        print("Error: No Gemini API key found.")
        print("\nTo get a free API key:")
        print("1. Visit https://aistudio.google.com")
        print("2. Create an account and get your API key")
        print("3. Set environment variable: set GEMINI_API_KEY=your_key_here")
        print("4. Or use --api-key argument")
        sys.exit(1)
    
    # Setup Gemini
    client = setup_gemini(api_key)
    
    # Template phase - collect field names
    print("=== TEMPLATE PHASE ===")
    template_fields = []
    config_fields = []
    
    if args.template:
        template_fields = extract_fields_from_template(args.template, client)
    
    if args.fields:
        config_fields = load_fields_from_config(args.fields)
    
    # Merge field lists
    field_names = merge_field_lists(template_fields, config_fields)
    
    if not field_names:
        print("Error: No field names found. Please check your template image or config file.")
        sys.exit(1)
    
    print(f"Total fields to extract: {len(field_names)}")
    print(f"Fields: {', '.join(field_names)}")
    print()
    
    # Extraction phase
    print("=== EXTRACTION PHASE ===")
    data_rows = []
    successful = 0
    failed = 0
    
    for i, form_path in enumerate(args.forms, 1):
        print(f"[{i}/{len(args.forms)}] Processing {form_path.name} ...")
        
        extracted_data = extract_form_data(form_path, field_names, client)
        
        data_rows.append({
            "filename": form_path.name,
            "data": extracted_data
        })
        
        # Check if extraction was successful (at least one field has data)
        has_data = any(value is not None for value in extracted_data.values())
        if has_data:
            successful += 1
        else:
            failed += 1
    
    print()
    
    # Create Excel output
    print("=== CREATING EXCEL OUTPUT ===")
    try:
        create_excel_output(data_rows, field_names, args.output)
    except Exception as e:
        print(f"Failed to create Excel file: {e}")
        sys.exit(1)
    
    # Summary
    print("\n=== SUMMARY ===")
    print(f"Total forms processed: {len(args.forms)}")
    print(f"Successfully extracted: {successful}")
    print(f"Failed: {failed}")
    print(f"Output saved to: {args.output}")


if __name__ == "__main__":
    main()
