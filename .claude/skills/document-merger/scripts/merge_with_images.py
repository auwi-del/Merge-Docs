#!/usr/bin/env python3
"""
Merge two .docx documents preserving ALL formatting and images.
Uses docxcompose to properly handle image migration (media files + rId remapping).

Usage:
  python merge_with_images.py <doc_a> <doc_b> <output_dir>
  python merge_with_images.py <doc_a> <doc_b> <output.docx>

If output_dir is a directory, output filename is auto-generated.
If output_dir ends with .docx, it's used as the full output path.
"""
import sys
import os
from docx import Document
from docxcompose.composer import Composer


def _patch_composer_for_broken_shapes():
    """
    Patch docxcompose Composer to handle VML shapes with missing r:id.
    Some documents have v:imagedata elements without r:id attributes,
    which causes a KeyError in the original add_shapes method.
    """
    from docxcompose.composer import Composer
    from docxcompose.utils import NS, xpath

    def safe_add_shapes(self, doc, element):
        shapes = xpath(element, ".//v:shape/v:imagedata")
        for shape in shapes:
            rid = shape.get("{%s}id" % NS["r"])
            if rid is None:
                # Skip shapes with missing r:id (broken reference)
                continue
            try:
                img_part = doc.part.rels[rid].target_part
                new_img_part = self.pkg.image_parts._get_by_sha1(img_part.sha1)
                if new_img_part is None:
                    from docxcompose.image import ImageWrapper
                    image = ImageWrapper(img_part)
                    new_img_part = self.pkg.image_parts._add_image_part(image)
                from docx.opc.constants import RELATIONSHIP_TYPE as RT
                new_rid = self.doc.part.relate_to(new_img_part, RT.IMAGE)
                shape.set("{%s}id" % NS["r"], new_rid)
            except KeyError:
                # Skip shapes with invalid r:id references
                continue

    Composer.add_shapes = safe_add_shapes


def merge_documents(doc_a_path, doc_b_path, output_path):
    """
    Merge two documents using docxcompose.
    docxcompose properly handles:
    - Image blob copying (word/media/*)
    - Relationship ID remapping (rId references in a:blip, v:imagedata)
    - Style migration and conflict resolution
    - Table and numbering preservation
    - Shape and diagram handling
    """
    # Apply patch for broken VML shapes
    _patch_composer_for_broken_shapes()

    print(f"Loading document A: {doc_a_path}")
    master = Document(doc_a_path)

    print(f"Loading document B: {doc_b_path}")
    doc_b = Document(doc_b_path)

    print("Merging with docxcompose (preserves images, tables, styles)...")
    composer = Composer(master)
    composer.append(doc_b)

    print(f"Saving merged document to: {output_path}")
    composer.save(output_path)
    print("Merge complete!")

    # Verify media files were copied
    import zipfile
    with zipfile.ZipFile(output_path, 'r') as z:
        media_files = [f for f in z.namelist() if 'media/' in f and not f.endswith('/')]
        print(f"  Media files in output: {len(media_files)}")

    return output_path


def main():
    if len(sys.argv) < 4:
        print("Usage: python merge_with_images.py <doc_a> <doc_b> <output_dir_or_path>")
        print("  <output_dir_or_path>  Directory for auto-named output, or full .docx path")
        sys.exit(1)

    doc_a_path = sys.argv[1]
    doc_b_path = sys.argv[2]
    output_arg = sys.argv[3]

    # Validate inputs
    if not os.path.exists(doc_a_path):
        print(f"Error: Document A not found: {doc_a_path}", file=sys.stderr)
        sys.exit(1)
    if not os.path.exists(doc_b_path):
        print(f"Error: Document B not found: {doc_b_path}", file=sys.stderr)
        sys.exit(1)

    # Determine output path
    if output_arg.endswith('.docx'):
        output_path = output_arg
    else:
        # Generate filename in the output directory
        base_a = os.path.splitext(os.path.basename(doc_a_path))[0]
        base_b = os.path.splitext(os.path.basename(doc_b_path))[0]
        # Shorten names if too long
        short_a = base_a[:20] if len(base_a) > 20 else base_a
        short_b = base_b[:20] if len(base_b) > 20 else base_b
        output_filename = f"合并-{short_a}+{short_b}.docx"
        output_path = os.path.join(output_arg, output_filename)

    # Ensure output directory exists
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)

    try:
        merge_documents(doc_a_path, doc_b_path, output_path)
    except Exception as e:
        import traceback
        print(f"Error: {e}", file=sys.stderr)
        traceback.print_exc(file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
