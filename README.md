# Suhuf Proofreader v1.2

**[Open the installation and download page](https://sjarkeen-creator.github.io/suhuf-proofreader/)**

Experimental Arabic proofreading for Word (.docx) documents using Ollama and Gemma 4. Developed by Suhuf Printing & Publishing.

## Getting started
Install Python 3 and Ollama, then run:

```sh
python -m pip install python-docx lxml
ollama pull gemma4:12b
python proofread.py manuscript.docx
```

On Windows, drag a DOCX onto proofread.bat. The default Ollama endpoint is localhost:11434; OLLAMA_URL overrides it. Use a trusted local endpoint for confidential manuscripts.

The tool produces a separate corrected document with tracked changes and a review report. It supports resuming interrupted work and flags risky edits for manual review. Complex Word elements may be skipped. Always review suggestions before accepting them; model output is not guaranteed correct.

## Contributing
Bug reports and pull requests are welcome. Use synthetic documents, not confidential manuscripts. Do not commit generated documents or progress files.

## License
MIT. Third-party models and libraries retain their own licenses; see [THIRD_PARTY_NOTICES.txt](THIRD_PARTY_NOTICES.txt). Suhuf branding is not licensed for endorsement.

## العربية

أداة محلية تجريبية لتدقيق النصوص العربية في ملفات Word باستخدام Ollama، مع مراجعة بشرية للتصحيحات.

## Türkçe

Ollama ile Word dosyalarındaki Arapça metinleri yerel olarak düzelten deneysel araç. Düzeltmeler insan denetimi gerektirir.

## Screenshot

![Proofreader command-line processing in progress](ChatGPT%20Image%20Dec%2022%2C%202026%2C%2008_11_09%20PM.png)
