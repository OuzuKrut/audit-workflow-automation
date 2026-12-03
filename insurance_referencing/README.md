# Insurance Referencing

Policy extraction and sequential reference assignment without OCR.

## Run

From this directory, install dependencies and launch:

```sh
python -m pip install -r requirements.txt
python sigorta_referans_v4.py
```

Choose a PDF, folder or ZIP, optionally supply an existing reference PDF, then preview before copying referenced documents. Unknown policy types receive no reference.

Use synthetic or authorized local input only. Source document field labels and interface text remain Turkish.
