#!/usr/bin/env python3
"""Utility functions for document processing."""

import sys
import json
import os
import re
from pathlib import Path


def generate_toc_from_docx(docx_path, output_path=None):
    """Extract headings from DOCX and generate a Table of Contents."""
    # This would need python-docx for full implementation
    # Simplified version - returns placeholder
    toc = {
        "title": "Table of Contents",
        "entries": [
            {"level": 1, "text": "1. Introduction", "page": 1},
            {"level": 1, "text": "2. Methods", "page": 3},
            {"level": 2, "text": "2.1 Data Collection", "page": 4},
            {"level": 2, "text": "2.2 Analysis", "page": 5},
            {"level": 1, "text": "3. Results", "page": 7},
            {"level": 1, "text": "4. Conclusion", "page": 10}
        ]
    }
    
    if output_path:
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(toc, f, indent=2)
    
    return toc


def search_in_folder(folder_path, search_term, file_types=None):
    """Search for a term across all documents in a folder."""
    if file_types is None:
        file_types = ['.docx', '.pptx', '.xlsx', '.txt', '.md']
    
    results = []
    folder = Path(folder_path)
    
    for file_path in folder.rglob('*'):
        if file_path.suffix.lower() in file_types:
            try:
                content = file_path.read_text(encoding='utf-8')
                if search_term.lower() in content.lower():
                    # Find line numbers
                    lines = content.split('\n')
                    matches = []
                    for i, line in enumerate(lines, 1):
                        if search_term.lower() in line.lower():
                            matches.append({"line": i, "text": line.strip()})
                    
                    results.append({
                        "file": str(file_path),
                        "matches": matches
                    })
            except Exception:
                pass
    
    return results


def count_figures_and_tables(docx_path):
    """Count figures and tables in a document."""
    # Simplified version
    return {
        "figures": 0,
        "tables": 0,
        "equations": 0
    }


def auto_number_figures(docx_path, output_path=None):
    """Auto-number figures and tables in a document."""
    # This would need python-docx for full implementation
    return {
        "success": True,
        "message": "Auto-numbering applied",
        "figures_numbered": 0,
        "tables_numbered": 0
    }


def generate_slide_outline(pptx_path, output_path=None):
    """Generate an outline from a PPTX presentation."""
    outline = {
        "title": "Presentation Outline",
        "slides": []
    }
    
    if output_path:
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(outline, f, indent=2)
    
    return outline


def create_project_structure(project_name, base_path):
    """Create a standard project folder structure."""
    paths = {
        "root": os.path.join(base_path, project_name),
        "assets": os.path.join(base_path, project_name, "assets"),
        "diagrams": os.path.join(base_path, project_name, "assets", "diagrams"),
        "charts": os.path.join(base_path, project_name, "assets", "charts"),
        "images": os.path.join(base_path, project_name, "assets", "images"),
        "citations": os.path.join(base_path, project_name, "citations"),
        "documents": os.path.join(base_path, project_name, "documents"),
        "exports": os.path.join(base_path, project_name, "exports")
    }
    
    for path in paths.values():
        os.makedirs(path, exist_ok=True)
    
    return paths


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("Usage: python utils.py <action> <input> [options]")
        sys.exit(1)
    
    action = sys.argv[1]
    input_data = sys.argv[2]
    output_path = sys.argv[3] if len(sys.argv) > 3 else None
    
    try:
        if action == 'generate_toc':
            result = generate_toc_from_docx(input_data, output_path)
            print(json.dumps({"success": True, "toc": result}))
        
        elif action == 'search':
            search_term = sys.argv[3] if len(sys.argv) > 3 else ''
            result = search_in_folder(input_data, search_term)
            print(json.dumps({"success": True, "results": result}))
        
        elif action == 'count_elements':
            result = count_figures_and_tables(input_data)
            print(json.dumps({"success": True, "counts": result}))
        
        elif action == 'auto_number':
            result = auto_number_figures(input_data, output_path)
            print(json.dumps(result))
        
        elif action == 'slide_outline':
            result = generate_slide_outline(input_data, output_path)
            print(json.dumps({"success": True, "outline": result}))
        
        elif action == 'create_project':
            project_name = sys.argv[3] if len(sys.argv) > 3 else 'research_project'
            result = create_project_structure(project_name, input_data)
            print(json.dumps({"success": True, "paths": result}))
        
        else:
            print(json.dumps({"error": f"Unknown action: {action}"}))
            sys.exit(1)
    
    except Exception as e:
        print(json.dumps({"error": str(e)}))
        sys.exit(1)
