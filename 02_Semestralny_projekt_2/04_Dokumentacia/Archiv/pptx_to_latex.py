#!/usr/bin/env python3
"""
Convert HTM_to_PDIX_Presentation_v4.pptx to LaTeX Beamer format.
Extracts text content and generates a compilable .tex file.
"""

from pptx import Presentation
import re

def clean_text(text):
    """Clean text for LaTeX compatibility."""
    if not text:
        return ""
    # Escape special LaTeX characters
    replacements = {
        '\\': '\\textbackslash ',
        '&': '\\&',
        '%': '\\%',
        '$': '\\$',
        '#': '\\#',
        '_': '\\_',
        '{': '\\{',
        '}': '\\}',
        '~': '\\textasciitilde ',
        '^': '\\textasciicircum ',
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    return text

def extract_text_from_shape(shape):
    """Extract text from a shape if it has a text frame."""
    if hasattr(shape, "text_frame"):
        return shape.text_frame.text.strip()
    return ""

def get_slide_content(slide):
    """Extract all text from a slide, organized by position."""
    texts = []
    for shape in slide.shapes:
        text = extract_text_from_shape(shape)
        if text:
            texts.append(text)
    return texts

def generate_latex(pptx_path, output_path):
    """Generate LaTeX file from PPTX."""
    prs = Presentation(pptx_path)

    latex_content = r"""\documentclass{beamer}
\usepackage[utf8]{inputenc}
\usepackage[slovak]{babel}
\usepackage{hyperref}
\usepackage{xcolor}
\usepackage{listings}

\usetheme{Madrid}
\usecolortheme{default}

% Custom colors matching presentation
\definecolor{teal}{RGB}{13, 148, 136}
\definecolor{amber}{RGB}{245, 158, 11}
\definecolor{red}{RGB}{220, 38, 38}
\definecolor{ink}{RGB}{10, 25, 41}

\setbeamercolor{structure}{fg=teal}
\setbeamercolor{title}{fg=white,bg=ink}
\setbeamercolor{frametitle}{fg=teal,bg=white}

\title{From Honeywell DCS to PI Vision}
\subtitle{Automated migration of operator screens}
\author{Ales \\ Refinery Automation Engineering}
\date{Semestral Project LS 2026}

\lstset{
    basicstyle=\ttfamily\small,
    breaklines=true,
    breakatwhitespace=true,
    backgroundcolor=\color{gray!10},
    frame=single,
}

\begin{document}

\frame{\titlepage}

"""

    # Process each slide
    for i, slide in enumerate(prs.slides, 1):
        texts = get_slide_content(slide)

        if not texts:
            continue

        # First text is usually the title
        title = clean_text(texts[0]) if texts else f"Slide {i}"

        # Rest is content
        content = []
        for text in texts[1:]:
            cleaned = clean_text(text)
            if cleaned and len(cleaned) > 3:
                content.append(cleaned)

        # Generate frame
        latex_content += f"\n\\begin{{frame}}\n"
        latex_content += f"\\frametitle{{{title}}}\n\n"

        if content:
            # Organize content into bullet points or sections
            for line in content:
                if line.isupper() and len(line) < 50:
                    # Section header
                    latex_content += f"\\section{{{line}}}\n"
                    latex_content += f"\\subsection{{{line}}}\n\n"
                else:
                    # Regular content
                    latex_content += f"\\item {line}\n"

        latex_content += "\n\\end{frame}\n"

    # Add final frame
    latex_content += r"""
\begin{frame}
\frametitle{Thank You}
\centering
\Large Questions and comments?
\end{frame}

\end{document}
"""

    # Write to file
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(latex_content)

    print(f"✓ LaTeX file generated: {output_path}")
    print(f"  Total slides: {len(prs.slides)}")
    print(f"\nTo compile:")
    print(f"  pdflatex {output_path}")
    print(f"  or")
    print(f"  xelatex {output_path}")

if __name__ == '__main__':
    pptx_file = r'C:\Users\baran\my things\Claude desktop work\semestralny projekt 2\HTM_to_PDIX_Presentation_v4.pptx'
    output_file = r'C:\Users\baran\my things\Claude desktop work\semestralny projekt 2\HTM_to_PDIX_Presentation.tex'

    generate_latex(pptx_file, output_file)
