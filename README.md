# cv

This is my CV in LaTeX. GitHub Actions rebuilds the PDF, the Word version and the web version automatically

- **Download the PDF:** https://github.com/4yru5/cv/raw/main/cv.pdf
- **Download the Word version:** https://github.com/4yru5/cv/raw/main/cv.docx
- **Web version:** https://4yru5.github.io/cv/

## License

This repository is licensed under the MIT [MIT LICENSE](LICENSE). 

## Word version

`cv.docx` is generated from `cv.tex` by [`build_docx.py`](build_docx.py) (pandoc + python-docx), so edit `cv.tex` only. To build it locally:

```bash
pip install python-docx  # needs pandoc installed too
python3 build_docx.py
```
