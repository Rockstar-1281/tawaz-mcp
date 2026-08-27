#!/usr/bin/env python3
"""Citation and bibliography management using bibtexparser."""

import sys
import json
import os
import re
from datetime import datetime


# Citation styles
CITATION_STYLES = {
    'apa': {
        'author_year': '({author}, {year})',
        'author_year_page': '({author}, {year}, p. {page})',
        'bibliography': '{author} ({year}). {title}. {journal}, {volume}({issue}), {pages}.'
    },
    'mla': {
        'author_year': '({author} {year})',
        'author_year_page': '({author} {year}, p. {page})',
        'bibliography': '{author}. "{title}." {journal}, vol. {volume}, no. {issue}, {year}, pp. {pages}.'
    },
    'chicago': {
        'author_year': '({author}, {year})',
        'author_year_page': '({author}, {year}, {page})',
        'bibliography': '{author}. {title}. {journal} {volume}, no. {issue} ({year}): {pages}.'
    },
    'ieee': {
        'author_year': '[{ref_number}]',
        'author_year_page': '[{ref_number}, p. {page}]',
        'bibliography': '[{ref_number}] {author}, "{title}," {journal}, vol. {volume}, no. {issue}, pp. {pages}, {year}.'
    }
}


def parse_bibtex(bibtex_content):
    """Parse BibTeX content and extract references."""
    references = []
    
    # Split by @ to get entries
    entries = re.split(r'@', bibtex_content)
    
    for entry in entries:
        if not entry.strip():
            continue
        
        # Match entry type and key
        match = re.match(r'(\w+)\{([^,]+),', entry)
        if not match:
            continue
        
        entry_type = match.group(1)
        cite_key = match.group(2).strip()
        
        ref = {
            'key': cite_key,
            'type': entry_type.lower(),
            'fields': {}
        }
        
        # Extract fields using improved regex
        # Handle both {value} and "value" formats
        field_pattern = r'(\w+)\s*=\s*(?:\{([^}]*)\}|"([^"]*)"|([^\s,]+))'
        fields = re.findall(field_pattern, entry)
        
        for field_name, val1, val2, val3 in fields:
            value = val1 or val2 or val3
            if value:
                ref['fields'][field_name.lower()] = value.strip()
        
        references.append(ref)
    
    return references


def parse_ris(ris_content):
    """Parse RIS content and extract references."""
    references = []
    current_ref = None
    
    for line in ris_content.strip().split('\n'):
        line = line.strip()
        if not line:
            if current_ref:
                references.append(current_ref)
                current_ref = None
            continue
        
        if line.startswith('TY  - '):
            current_ref = {
                'key': '',
                'type': line[6:].lower(),
                'fields': {}
            }
        elif current_ref and '  - ' in line:
            tag, value = line.split('  - ', 1)
            tag = tag.strip().lower()
            
            if tag == 'id':
                current_ref['key'] = value
            elif tag in ['au', 'a1']:
                if 'author' not in current_ref['fields']:
                    current_ref['fields']['author'] = []
                current_ref['fields']['author'].append(value)
            elif tag == 'ti' or tag == 't1':
                current_ref['fields']['title'] = value
            elif tag == 'py' or tag == 'y1':
                current_ref['fields']['year'] = value[:4]
            elif tag == 'jo' or tag == 'j2':
                current_ref['fields']['journal'] = value
            elif tag == 'vl':
                current_ref['fields']['volume'] = value
            elif tag == 'is':
                current_ref['fields']['issue'] = value
            elif tag == 'sp':
                current_ref['fields']['pages'] = value
            elif tag == 'do':
                current_ref['fields']['doi'] = value
            elif tag == 'ur':
                current_ref['fields']['url'] = value
            elif tag == 'ab':
                current_ref['fields']['abstract'] = value
    
    if current_ref:
        references.append(current_ref)
    
    return references


def parse_json_references(json_content):
    """Parse JSON reference list."""
    if isinstance(json_content, str):
        data = json.loads(json_content)
    else:
        data = json_content
    
    references = []
    for item in data:
        ref = {
            'key': item.get('key', item.get('cite_key', '')),
            'type': item.get('type', 'article'),
            'fields': {}
        }
        
        # Map common field names
        field_map = {
            'author': 'author',
            'title': 'title',
            'year': 'year',
            'journal': 'journal',
            'volume': 'volume',
            'issue': 'issue',
            'pages': 'pages',
            'doi': 'doi',
            'url': 'url',
            'publisher': 'publisher',
            'booktitle': 'booktitle'
        }
        
        for src, dst in field_map.items():
            if src in item:
                ref['fields'][dst] = item[src]
        
        references.append(ref)
    
    return references


def format_author_apa(author_str):
    """Format author name for APA style."""
    if not author_str:
        return "Unknown"
    
    if isinstance(author_str, list):
        author_str = ' and '.join(author_str)
    
    # Handle "Last, First" format
    if ',' in author_str:
        return author_str
    
    # Handle "First Last" format
    parts = author_str.strip().split()
    if len(parts) >= 2:
        return f"{parts[-1]}, {parts[0][0]}."
    
    return author_str


def format_citation(ref, style='apa', ref_number=1, page=None):
    """Format a citation in the specified style."""
    fields = ref.get('fields', {})
    style_config = CITATION_STYLES.get(style, CITATION_STYLES['apa'])
    
    author = format_author_apa(fields.get('author', ''))
    year = fields.get('year', 'n.d.')
    
    if style == 'ieee':
        template = style_config['author_year']
        citation = template.format(ref_number=ref_number)
    else:
        template = style_config['author_year']
        citation = template.format(author=author, year=year)
    
    if page:
        template = style_config.get('author_year_page', citation)
        if style == 'ieee':
            citation = template.format(ref_number=ref_number, page=page)
        else:
            citation = template.format(author=author, year=year, page=page)
    
    return citation


def format_bibliography(ref, style='apa', ref_number=1):
    """Format a reference for bibliography."""
    fields = ref.get('fields', {})
    style_config = CITATION_STYLES.get(style, CITATION_STYLES['apa'])
    
    author = format_author_apa(fields.get('author', ''))
    year = fields.get('year', 'n.d.')
    title = fields.get('title', 'Untitled')
    journal = fields.get('journal', fields.get('booktitle', ''))
    volume = fields.get('volume', '')
    issue = fields.get('issue', '')
    pages = fields.get('pages', '')
    
    if style == 'ieee':
        template = style_config['bibliography']
        entry = template.format(
            ref_number=ref_number,
            author=author,
            title=title,
            journal=journal,
            volume=volume,
            issue=issue,
            pages=pages,
            year=year
        )
    else:
        template = style_config['bibliography']
        entry = template.format(
            author=author,
            year=year,
            title=title,
            journal=journal,
            volume=volume,
            issue=issue,
            pages=pages
        )
    
    return entry


def generate_bibliography(references, style='apa', output_path=None):
    """Generate a formatted bibliography."""
    bibliography = []
    
    # Sort by author last name
    sorted_refs = sorted(references, 
                        key=lambda r: r.get('fields', {}).get('author', 'zzz'))
    
    for i, ref in enumerate(sorted_refs, 1):
        entry = format_bibliography(ref, style, i)
        bibliography.append(entry)
    
    bib_text = '\n\n'.join(bibliography)
    
    if output_path:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(bib_text)
    
    return bib_text


def insert_citation(text, citation_key, references, style='apa'):
    """Insert a citation into text at the specified position."""
    # Find the reference
    ref = None
    ref_number = 1
    for i, r in enumerate(references, 1):
        if r['key'] == citation_key:
            ref = r
            ref_number = i
            break
    
    if not ref:
        return text, False
    
    citation = format_citation(ref, style, ref_number)
    return f"{text} {citation}", True


def extract_references_from_docx(docx_content):
    """Extract references from a DOCX file (simplified)."""
    # This would need python-docx for full implementation
    # For now, return empty list
    return []


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("Usage: python citations.py <action> <input> [options]")
        print("Actions: parse_bibtex, parse_ris, parse_json, format_citation, generate_bib")
        sys.exit(1)
    
    action = sys.argv[1]
    input_data = sys.argv[2]
    output_path = sys.argv[3] if len(sys.argv) > 3 else None
    style = sys.argv[4] if len(sys.argv) > 4 else 'apa'
    
    try:
        if action == 'parse_bibtex':
            with open(input_data, 'r', encoding='utf-8') as f:
                content = f.read()
            references = parse_bibtex(content)
            print(json.dumps({"success": True, "references": references, "count": len(references)}))
        
        elif action == 'parse_ris':
            with open(input_data, 'r', encoding='utf-8') as f:
                content = f.read()
            references = parse_ris(content)
            print(json.dumps({"success": True, "references": references, "count": len(references)}))
        
        elif action == 'parse_json':
            with open(input_data, 'r', encoding='utf-8') as f:
                content = f.read()
            references = parse_json_references(content)
            print(json.dumps({"success": True, "references": references, "count": len(references)}))
        
        elif action == 'format_citation':
            data = json.loads(input_data)
            citation = format_citation(data, style)
            print(json.dumps({"success": True, "citation": citation}))
        
        elif action == 'generate_bib':
            references = json.loads(input_data)
            bib = generate_bibliography(references, style, output_path)
            print(json.dumps({"success": True, "bibliography": bib}))
        
        else:
            print(json.dumps({"error": f"Unknown action: {action}"}))
            sys.exit(1)
    
    except Exception as e:
        print(json.dumps({"error": str(e)}))
        sys.exit(1)
