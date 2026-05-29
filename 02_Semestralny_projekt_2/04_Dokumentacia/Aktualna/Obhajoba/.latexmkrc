# .latexmkrc — project-level latexmk configuration
# Poster_EN.tex uses fontspec, which requires lualatex (not pdflatex).

$pdf_mode = 4;                            # 4 = use lualatex to produce PDF
$lualatex = 'lualatex %O %S';
$out_dir  = '.';                          # keep output in same folder
