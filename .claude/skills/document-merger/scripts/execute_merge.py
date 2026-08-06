#!/usr/bin/env python3
"""
Execute document merge based on confirmed merge_plan configuration.
Delegates to execute_merge_simple.py for the actual merge logic.

Usage: python execute_merge.py <doc_a> <doc_b> <config.json> <output.docx>
"""
import sys
import os

# Import the real merge logic from execute_merge_simple
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from execute_merge_simple import merge_documents, load_config


def main():
    if len(sys.argv) < 5:
        print("Usage: python execute_merge.py <doc_a> <doc_b> <config.json> <output.docx>")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    config_path = sys.argv[3]
    output_path = sys.argv[4]

    # Validate inputs
    for path, name in [(doc_a_path, "Document A"), (doc_b_path, "Document B"), (config_path, "Config")]:
        if not os.path.exists(path):
            print(f"Error: {name} not found: {path}", file=sys.stderr)
            sys.exit(1)

    # Ensure output directory exists
    output_dir = os.path.dirname(os.path.abspath(output_path))
    if not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    try:
        config = load_config(config_path)
        merge_documents(doc_a_path, doc_b_path, config, output_path)

    except Exception as e:
        import traceback
        print(f"Error: {e}", file=sys.stderr)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
