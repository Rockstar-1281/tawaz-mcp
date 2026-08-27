#!/usr/bin/env python3
"""Generate charts using Matplotlib from data."""

import sys
import json
import os
import matplotlib
matplotlib.use('Agg')  # Non-interactive backend
import matplotlib.pyplot as plt
import numpy as np


def create_bar_chart(data, output_path, title="Bar Chart", xlabel="X", ylabel="Y"):
    """Create a bar chart from data."""
    fig, ax = plt.subplots(figsize=(10, 6))
    
    if isinstance(data, dict):
        labels = list(data.keys())
        values = list(data.values())
    elif isinstance(data, list) and len(data) == 2:
        labels, values = data
    else:
        labels = [str(i) for i in range(len(data))]
        values = data
    
    colors = plt.cm.Set3(np.linspace(0, 1, len(labels)))
    bars = ax.bar(labels, values, color=colors)
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    
    # Add value labels on bars
    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.01,
                f'{val}', ha='center', va='bottom')
    
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


def create_line_chart(data, output_path, title="Line Chart", xlabel="X", ylabel="Y"):
    """Create a line chart from data."""
    fig, ax = plt.subplots(figsize=(10, 6))
    
    if isinstance(data, dict):
        for label, values in data.items():
            ax.plot(values, marker='o', label=label)
        ax.legend()
    elif isinstance(data, list) and len(data) == 2:
        x, y = data
        ax.plot(x, y, marker='o', color='steelblue')
    else:
        ax.plot(data, marker='o', color='steelblue')
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.grid(True, alpha=0.3)
    
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


def create_scatter_plot(data, output_path, title="Scatter Plot", xlabel="X", ylabel="Y"):
    """Create a scatter plot from data."""
    fig, ax = plt.subplots(figsize=(10, 6))
    
    if isinstance(data, dict) and 'x' in data and 'y' in data:
        ax.scatter(data['x'], data['y'], alpha=0.6, c='steelblue', edgecolors='w', s=100)
    elif isinstance(data, list) and len(data) == 2:
        x, y = data
        ax.scatter(x, y, alpha=0.6, c='steelblue', edgecolors='w', s=100)
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.grid(True, alpha=0.3)
    
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


def create_pie_chart(data, output_path, title="Pie Chart"):
    """Create a pie chart from data."""
    fig, ax = plt.subplots(figsize=(10, 8))
    
    if isinstance(data, dict):
        labels = list(data.keys())
        values = list(data.values())
    else:
        labels = [f'Item {i+1}' for i in range(len(data))]
        values = data
    
    colors = plt.cm.Set3(np.linspace(0, 1, len(labels)))
    wedges, texts, autotexts = ax.pie(values, labels=labels, colors=colors,
                                       autopct='%1.1f%%', startangle=90)
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


def create_heatmap(data, output_path, title="Heatmap", xlabel="X", ylabel="Y"):
    """Create a heatmap from 2D data."""
    fig, ax = plt.subplots(figsize=(10, 8))
    
    if isinstance(data, dict):
        row_labels = data.get('rows', [])
        col_labels = data.get('cols', [])
        matrix = data.get('data', [])
    else:
        matrix = data
        row_labels = [f'Row {i+1}' for i in range(len(matrix))]
        col_labels = [f'Col {i+1}' for i in range(len(matrix[0]) if matrix else 0)]
    
    im = ax.imshow(matrix, cmap='YlOrRd', aspect='auto')
    
    ax.set_xticks(range(len(col_labels)))
    ax.set_yticks(range(len(row_labels)))
    ax.set_xticklabels(col_labels)
    ax.set_yticklabels(row_labels)
    
    # Add text annotations
    for i in range(len(row_labels)):
        for j in range(len(col_labels)):
            text = ax.text(j, i, f'{matrix[i][j]:.1f}',
                           ha="center", va="center", color="black")
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    
    plt.colorbar(im)
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


def create_grouped_bar(data, output_path, title="Grouped Bar Chart", xlabel="X", ylabel="Y"):
    """Create a grouped bar chart for comparison."""
    fig, ax = plt.subplots(figsize=(12, 6))
    
    if isinstance(data, dict):
        categories = data.get('categories', [])
        groups = data.get('groups', {})
    else:
        categories = [f'Cat {i+1}' for i in range(len(data))]
        groups = {f'Group {i+1}': row for i, row in enumerate(data)}
    
    x = np.arange(len(categories))
    width = 0.8 / len(groups)
    
    for i, (group_name, values) in enumerate(groups.items()):
        offset = (i - len(groups)/2 + 0.5) * width
        bars = ax.bar(x + offset, values, width, label=group_name)
    
    ax.set_title(title, fontsize=14, fontweight='bold')
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.set_xticks(x)
    ax.set_xticklabels(categories)
    ax.legend()
    ax.grid(True, alpha=0.3, axis='y')
    
    plt.tight_layout()
    plt.savefig(output_path, dpi=150, bbox_inches='tight')
    plt.close()
    return output_path


if __name__ == '__main__':
    if len(sys.argv) < 4:
        print("Usage: python charts.py <type> <data_json> <output_path> [title] [xlabel] [ylabel]")
        sys.exit(1)
    
    chart_type = sys.argv[1]
    data_input = sys.argv[2]
    output_path = sys.argv[3]
    title = sys.argv[4] if len(sys.argv) > 4 else "Chart"
    xlabel = sys.argv[5] if len(sys.argv) > 5 else "X"
    ylabel = sys.argv[6] if len(sys.argv) > 6 else "Y"
    
    # Support both JSON string and file path
    if os.path.isfile(data_input):
        with open(data_input, 'r', encoding='utf-8') as f:
            data = json.load(f)
    else:
        data = json.loads(data_input)
    
    # Create output directory if it doesn't exist
    os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
    
    try:
        if chart_type == 'bar':
            result = create_bar_chart(data, output_path, title, xlabel, ylabel)
        elif chart_type == 'line':
            result = create_line_chart(data, output_path, title, xlabel, ylabel)
        elif chart_type == 'scatter':
            result = create_scatter_plot(data, output_path, title, xlabel, ylabel)
        elif chart_type == 'pie':
            result = create_pie_chart(data, output_path, title)
        elif chart_type == 'heatmap':
            result = create_heatmap(data, output_path, title, xlabel, ylabel)
        elif chart_type == 'grouped_bar':
            result = create_grouped_bar(data, output_path, title, xlabel, ylabel)
        else:
            print(json.dumps({"error": f"Unknown chart type: {chart_type}"}))
            sys.exit(1)
        
        print(json.dumps({"success": True, "output": result}))
    except Exception as e:
        print(json.dumps({"error": str(e)}))
        sys.exit(1)
