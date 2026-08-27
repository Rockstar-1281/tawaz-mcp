#!/usr/bin/env python3
"""Generate diagrams using Graphviz from text descriptions."""

import sys
import json
import os
from graphviz import Digraph


def create_flowchart(description, output_path, title="Flowchart"):
    """Create a flowchart from a description."""
    dot = Digraph(comment=title)
    dot.attr(label=title, labelloc='t', fontsize='20')
    dot.attr('node', shape='box', style='rounded,filled', fillcolor='lightblue')
    
    # Parse simple flowchart syntax: A -> B -> C
    lines = description.strip().split('\n')
    nodes = {}
    
    for line in lines:
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        
        if '->' in line:
            parts = [p.strip() for p in line.split('->')]
            for i in range(len(parts) - 1):
                src, dst = parts[i], parts[i + 1]
                if src not in nodes:
                    nodes[src] = src.replace(' ', '_')
                    dot.node(nodes[src], src)
                if dst not in nodes:
                    nodes[dst] = dst.replace(' ', '_')
                    dot.node(nodes[dst], dst)
                dot.edge(nodes[src], nodes[dst])
        elif ':' in line:
            # Custom node: label:shape
            label, shape = line.split(':', 1)
            label = label.strip()
            shape = shape.strip()
            if label not in nodes:
                nodes[label] = label.replace(' ', '_')
                dot.node(nodes[label], label, shape=shape)
    
    dot.render(output_path, format='png', cleanup=True)
    return output_path + '.png'


def create_mermaid(description, output_path, title="Diagram"):
    """Create a diagram from Mermaid syntax and render to PNG."""
    # Save mermaid file
    mermaid_path = output_path + '.mmd'
    with open(mermaid_path, 'w') as f:
        f.write(description)
    
    # Try to render with mmdc (mermaid-cli) if available
    try:
        import subprocess
        result = subprocess.run(
            ['mmdc', '-i', mermaid_path, '-o', output_path + '.png', '-b', 'white'],
            capture_output=True, text=True
        )
        if result.returncode == 0:
            os.remove(mermaid_path)
            return output_path + '.png'
    except FileNotFoundError:
        pass
    
    # Fallback: create a simple flowchart from mermaid syntax
    dot = Digraph(comment=title)
    dot.attr(label=title, labelloc='t', fontsize='20')
    dot.attr('node', shape='box', style='rounded,filled', fillcolor='lightyellow')
    
    # Parse simple mermaid flowchart
    for line in description.strip().split('\n'):
        line = line.strip()
        if '-->' in line:
            parts = [p.strip() for p in line.split('-->')]
            if len(parts) == 2:
                src, dst = parts
                dot.edge(src.replace(' ', '_'), dst.replace(' ', '_'))
    
    dot.render(output_path, format='png', cleanup=True)
    os.remove(mermaid_path)
    return output_path + '.png'


def create_org_chart(organization, output_path, title="Organization Chart"):
    """Create an org chart from a JSON structure."""
    dot = Digraph(comment=title)
    dot.attr(label=title, labelloc='t', fontsize='20')
    dot.attr('node', shape='box', style='filled', fillcolor='lightgreen')
    
    def add_nodes(parent, data, level=0):
        if isinstance(data, dict):
            for key, value in data.items():
                node_id = f"{parent}_{key}".replace(' ', '_')
                dot.node(node_id, key)
                if parent:
                    dot.edge(parent, node_id)
                add_nodes(node_id, value, level + 1)
        elif isinstance(data, list):
            for item in data:
                node_id = f"{parent}_{item}".replace(' ', '_')
                dot.node(node_id, item)
                dot.edge(parent, node_id)
    
    if isinstance(organization, str):
        organization = json.loads(organization)
    
    root = list(organization.keys())[0] if isinstance(organization, dict) else "Root"
    add_nodes(None, organization)
    
    dot.render(output_path, format='png', cleanup=True)
    return output_path + '.png'


def create_mind_map(central_idea, branches, output_path, title="Mind Map"):
    """Create a mind map from central idea and branches."""
    dot = Digraph(comment=title)
    dot.attr(label=title, labelloc='t', fontsize='20')
    dot.attr('node', shape='ellipse', style='filled', fillcolor='lightyellow')
    dot.attr('rankdir', 'LR')
    
    # Central node
    central_id = central_idea.replace(' ', '_')
    dot.node(central_id, central_idea, shape='doubleoctagon', fillcolor='orange', fontsize='16')
    
    if isinstance(branches, str):
        branches = json.loads(branches)
    
    for branch_name, subtopics in branches.items():
        branch_id = f"{central_id}_{branch_name}".replace(' ', '_')
        dot.node(branch_id, branch_name, fillcolor='lightblue')
        dot.edge(central_id, branch_id)
        
        if isinstance(subtopics, list):
            for topic in subtopics:
                topic_id = f"{branch_id}_{topic}".replace(' ', '_')
                dot.node(topic_id, topic, fillcolor='lightgreen')
                dot.edge(branch_id, topic_id)
    
    dot.render(output_path, format='png', cleanup=True)
    return output_path + '.png'


if __name__ == '__main__':
    if len(sys.argv) < 4:
        print("Usage: python diagrams.py <type> <description_json> <output_path>")
        sys.exit(1)
    
    diagram_type = sys.argv[1]
    description = sys.argv[2]
    output_path = sys.argv[3]
    
    # Support both string and file path for description
    if os.path.isfile(description):
        with open(description, 'r', encoding='utf-8') as f:
            description = f.read()
    
    # Create output directory if it doesn't exist
    os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
    
    try:
        if diagram_type == 'flowchart':
            result = create_flowchart(description, output_path)
        elif diagram_type == 'mermaid':
            result = create_mermaid(description, output_path)
        elif diagram_type == 'orgchart':
            result = create_org_chart(description, output_path)
        elif diagram_type == 'mindmap':
            data = json.loads(description) if not os.path.isfile(description) else json.load(open(description))
            result = create_mind_map(
                data.get('central', 'Central Idea'),
                data.get('branches', {}),
                output_path
            )
        else:
            print(json.dumps({"error": f"Unknown diagram type: {diagram_type}"}))
            sys.exit(1)
        
        print(json.dumps({"success": True, "output": result}))
    except Exception as e:
        print(json.dumps({"error": str(e)}))
        sys.exit(1)
