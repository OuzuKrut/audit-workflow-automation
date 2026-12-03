# Personnel Analysis

Social security personnel reports and entry/exit analysis; optional OCR.

## Run

From this directory, install dependencies and launch:

```sh
python -m pip install -r requirements.txt
python main.py
```

OCR is optional and requires Tesseract. Configure branch aliases in `config.json`. Run `python -m unittest discover -s tests` for included synthetic tests.

Use synthetic or authorized local input only. Source document field labels and interface text remain Turkish.
