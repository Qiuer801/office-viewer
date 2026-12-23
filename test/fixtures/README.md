# Test fixtures

- `legacy-sample.doc` — a minimal legacy OLE Word 97 document downloaded from
  the public Elysia Tools DOC sample page (https://elysiatools.com/zh/samples/doc-samples)
  and used only by the parser checks to verify the `.doc` fallback path. It is
  not part of the packaged extension.
- `make_docx.py` — generates `sample/demo.docx` and `sample/banner.png`.
- `make_samples.mjs` — generates the Excel test workbooks in `sample/`.
- `make_encrypted.cjs` — generates password-protected copies of
  `sample/demo.xlsx`, `sample/demo.docx`, and the paired style fixtures for
  the encrypted-file tests. The password is `office-demo`.
- `make_style_fixtures.py` — generates paired Word and Excel documents whose
  text/values are identical but whose fonts, colours, shading, and styles
  differ. `test/style-check.ts` and the formatting-only webview checks use
  these files to verify formatting-aware diffing.
