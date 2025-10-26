#!/usr/bin/env python3
"""
DOCX File Comparator
Compares two DOCX files to check if everything in the first file is present in the second file.
Generates HTML reports for detailed analysis.
"""

import sys
import os
from datetime import datetime
from docx import Document
from docx.document import Document as DocumentObject


def extract_text_with_formatting(doc: DocumentObject) -> list:
    """Extract all text with formatting information from a DOCX document."""
    text_elements = []
    
    # Process paragraphs
    for paragraph in doc.paragraphs:
        # Include all paragraphs, even empty ones (they might be significant)
        text_elements.append({
            'text': paragraph.text,
            'style': paragraph.style.name if paragraph.style else None,
            'runs': [
                {
                    'text': run.text,
                    'bold': run.bold,
                    'italic': run.italic,
                    'underline': run.underline
                }
                for run in paragraph.runs
            ]
        })
    
    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    text_elements.append({
                        'text': paragraph.text,
                        'style': paragraph.style.name if paragraph.style else None,
                        'runs': [
                            {
                                'text': run.text,
                                'bold': run.bold,
                                'italic': run.italic,
                                'underline': run.underline
                            }
                            for run in paragraph.runs
                        ]
                    })
    
    return text_elements


def generate_html_report(file1_path: str, file2_path: str, result: dict) -> str:
    """Generate an HTML report for the comparison results."""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_filename = f"comparison_report_{timestamp}.html"
    
    # Get just the filenames without paths
    file1_name = os.path.basename(file1_path)
    file2_name = os.path.basename(file2_path)
    
    # Generate HTML content
    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>DOCX Comparison Report</title>
    <style>
        body {{
            font-family: Arial, sans-serif;
            margin: 20px;
            background-color: #f5f5f5;
        }}
        .container {{
            max-width: 1000px;
            margin: 0 auto;
            background-color: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }}
        h1 {{
            color: #333;
            text-align: center;
            border-bottom: 2px solid #007cba;
            padding-bottom: 10px;
        }}
        .file-info {{
            background-color: #e9f7fe;
            padding: 15px;
            border-radius: 5px;
            margin: 15px 0;
        }}
        .results {{
            background-color: #f9f9f9;
            padding: 15px;
            border-radius: 5px;
            margin: 15px 0;
        }}
        .missing {{
            background-color: #ffeaea;
            padding: 15px;
            border-radius: 5px;
            margin: 15px 0;
        }}
        .identical {{
            background-color: #eaffea;
            padding: 15px;
            border-radius: 5px;
            margin: 15px 0;
            text-align: center;
            font-weight: bold;
            font-size: 1.2em;
            color: #2e7d32;
        }}
        .not-identical {{
            background-color: #fff3e0;
            padding: 15px;
            border-radius: 5px;
            margin: 15px 0;
            text-align: center;
            font-weight: bold;
            font-size: 1.2em;
            color: #ef6c00;
        }}
        .missing-item {{
            background-color: #ffdddd;
            padding: 10px;
            margin: 5px 0;
            border-left: 4px solid #f44336;
            border-radius: 3px;
        }}
        table {{
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
        }}
        th, td {{
            border: 1px solid #ddd;
            padding: 12px;
            text-align: left;
        }}
        th {{
            background-color: #f2f2f2;
        }}
        tr:nth-child(even) {{
            background-color: #f9f9f9;
        }}
        .footer {{
            text-align: center;
            margin-top: 20px;
            color: #666;
            font-size: 0.9em;
        }}
    </style>
</head>
<body>
    <div class="container">
        <h1>DOCX Comparison Report</h1>
        
        <div class="file-info">
            <h2>File Information</h2>
            <p><strong>File 1 (Source):</strong> {file1_name}</p>
            <p><strong>File 2 (Target):</strong> {file2_name}</p>
            <p><strong>Comparison Date:</strong> {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}</p>
        </div>
        
        <div class="results">
            <h2>Comparison Results</h2>
            <table>
                <tr>
                    <th>Metric</th>
                    <th>File 1</th>
                    <th>File 2</th>
                </tr>
                <tr>
                    <td>Total Elements</td>
                    <td>{result['file1_elements_count']}</td>
                    <td>{result['file2_elements_count']}</td>
                </tr>
                <tr>
                    <td>Non-empty Text Elements</td>
                    <td>{result['comparison_details']['file1_text_count']}</td>
                    <td>{result['comparison_details']['file2_text_count']}</td>
                </tr>
                <tr>
                    <td>Missing Elements</td>
                    <td colspan="2">{result['total_missing']}</td>
                </tr>
            </table>
        </div>
"""
    
    # Add results summary
    if result['files_identical']:
        html_content += f"""
        <div class="identical">
            <h2>Files are IDENTICAL!</h2>
            <p>All content from {file1_name} is present in {file2_name}</p>
        </div>
        """
    else:
        html_content += f"""
        <div class="not-identical">
            <h2>Files are NOT identical</h2>
            <p>{result['total_missing']} element(s) from {file1_name} are missing in {file2_name}</p>
        </div>
        """
    
    # Add missing elements if any
    if result['missing_texts']:
        html_content += f"""
        <div class="missing">
            <h2>Missing Elements</h2>
            <p>The following elements from <strong>{file1_name}</strong> were not found in <strong>{file2_name}</strong>:</p>
        """
        
        for i, text in enumerate(result['missing_texts'], 1):
            # Escape HTML characters
            escaped_text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            html_content += f"""
            <div class="missing-item">
                <strong>{i}.</strong> {escaped_text}
            </div>
            """
        
        html_content += """
        </div>
        """
    
    html_content += f"""
        <div class="footer">
            <p>Generated by DOCX Comparator</p>
        </div>
    </div>
</body>
</html>
"""
    
    # Write HTML report to file
    with open(report_filename, 'w', encoding='utf-8') as f:
        f.write(html_content)
    
    return report_filename


def compare_docx_files(file1_path: str, file2_path: str) -> dict:
    """
    Compare two DOCX files to check if everything in file1 is present in file2.
    
    Returns:
        dict: Comparison results with details
    """
    try:
        # Load documents
        doc1 = Document(file1_path)
        doc2 = Document(file2_path)
    except Exception as e:
        return {
            'error': f"Failed to load documents: {str(e)}",
            'files_identical': False
        }
    
    # Extract text with formatting
    elements1 = extract_text_with_formatting(doc1)
    elements2 = extract_text_with_formatting(doc2)
    
    # Convert elements to text strings for comparison
    texts1 = [elem['text'] for elem in elements1 if elem['text'].strip()]
    texts2 = [elem['text'] for elem in elements2 if elem['text'].strip()]
    
    # Check if all texts from file1 are present in file2
    missing_texts = []
    for text in texts1:
        # Check if text exists in file2 (exact match)
        if text not in texts2:
            # Also check if it's a partial match (for more flexible comparison)
            found_partial = any(text in t2 or t2 in text for t2 in texts2)
            if not found_partial:
                missing_texts.append(text)
    
    # Check if files are identical
    files_identical = len(missing_texts) == 0 and len(texts1) == len(texts2)
    
    return {
        'files_identical': files_identical,
        'file1_elements_count': len(elements1),
        'file2_elements_count': len(elements2),
        'missing_texts': missing_texts,
        'total_missing': len(missing_texts),
        'comparison_details': {
            'file1_text_count': len(texts1),
            'file2_text_count': len(texts2)
        }
    }


def main():
    """Main function to run the DOCX comparator."""
    if len(sys.argv) != 3:
        print("Usage: python docx_comparator.py <file1.docx> <file2.docx>")
        print("Compares two DOCX files to check if everything in file1 is present in file2.")
        sys.exit(1)
    
    file1_path = sys.argv[1]
    file2_path = sys.argv[2]
    
    print(f"Comparing DOCX files:")
    print(f"  File 1: {file1_path}")
    print(f"  File 2: {file2_path}")
    print()
    
    result = compare_docx_files(file1_path, file2_path)
    
    if 'error' in result:
        print(f"Error: {result['error']}")
        sys.exit(1)
    
    print(f"File 1 elements: {result['file1_elements_count']}")
    print(f"File 2 elements: {result['file2_elements_count']}")
    print()
    
    # Generate HTML report
    report_file = generate_html_report(file1_path, file2_path, result)
    print(f"HTML report generated: {report_file}")
    
    # Print results
    if result['files_identical']:
        print("Files are identical!")
    else:
        print(f"Files are NOT identical")
        print(f"  Missing elements: {result['total_missing']}")
        
        if result['missing_texts']:
            print("\nMissing texts:")
            for i, text in enumerate(result['missing_texts'][:10], 1):  # Show first 10
                print(f"  {i}. {text[:100]}{'...' if len(text) > 100 else ''}")
            if len(result['missing_texts']) > 10:
                print(f"  ... and {len(result['missing_texts']) - 10} more")
    
    # Print clickable link
    abs_path = os.path.abspath(report_file)
    print(f"\nClick to open report: file:///{abs_path.replace(os.sep, '/')}")


if __name__ == "__main__":
    main()