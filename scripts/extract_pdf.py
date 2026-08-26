#!/usr/bin/env python3
"""
extract_pdf.py — Extract embedded PDF from an Income Tax portal Java-serialized file.

The IT portal wraps PDF forms in a Java serialization envelope. This script finds the
%PDF- marker in the binary data and writes out everything from that point as a clean PDF.

Usage:
    python extract_pdf.py <input_file> <output_file>

Returns exit code 0 on success, 1 on failure.
"""
import sys
import os


def extract_pdf(input_path: str, output_path: str) -> bool:
    """
    Extract embedded PDF from a Java-serialized IT portal file.

    Args:
        input_path:  Path to the Form_pdf_*.pdf or ACK*.pdf file
        output_path: Where to write the extracted real PDF

    Returns:
        True on success, False if no PDF marker found
    """
    with open(input_path, 'rb') as f:
        data = f.read()

    pdf_start = data.find(b'%PDF-')
    if pdf_start == -1:
        print(f"ERROR: No PDF marker found in {input_path}", file=sys.stderr)
        print("       The file may already be a real PDF, or it may be corrupted.", file=sys.stderr)
        return False

    pdf_data = data[pdf_start:]

    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    with open(output_path, 'wb') as f:
        f.write(pdf_data)

    size_kb = len(pdf_data) / 1024
    print(f"Extracted {size_kb:.1f} KB PDF → {output_path}")
    return True


def read_itr_text(input_path: str) -> str:
    """
    Convenience function: extract the embedded PDF and return its full text content.

    Args:
        input_path: Path to the Form_pdf_*.pdf file

    Returns:
        Full text of all pages joined with newlines, or empty string on failure
    """
    import io
    try:
        import pdfplumber
    except ImportError:
        print("pdfplumber not installed. Run: pip install pdfplumber", file=sys.stderr)
        return ""

    with open(input_path, 'rb') as f:
        data = f.read()

    pdf_start = data.find(b'%PDF-')
    if pdf_start == -1:
        return ""

    pdf_bytes = io.BytesIO(data[pdf_start:])
    pages_text = []
    with pdfplumber.open(pdf_bytes) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text:
                pages_text.append(f"=== PAGE {i+1} ===\n{text}")

    return "\n\n".join(pages_text)


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print(f"Usage: {sys.argv[0]} <input_file> <output_file>")
        sys.exit(1)

    success = extract_pdf(sys.argv[1], sys.argv[2])
    sys.exit(0 if success else 1)
