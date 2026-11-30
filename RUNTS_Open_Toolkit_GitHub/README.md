# RUNTS Open Toolkit

Experimental Python toolkit for working with publicly accessible statutes in Italy's National Register of Third Sector Entities (RUNTS).

## Current features

- Import the official register (including from a local Excel file) and classify its seven sections.
- Retrieve C02 statute documents from public pages, using sequential requests, pauses and a persistent SQLite queue.
- Preserve originals, inspect PDF and CMS/P7M structure, and calculate SHA-256 fingerprints. This is not a cryptographic signature verification service.
- Export provenance metadata to JSON and registers to Excel.
- Resume a national campaign and review acquisition outcomes.

## Installation

Use Python 3.10 or later. On Windows, run these commands from the repository root in Command Prompt:

```bat
py -3 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe app\statuti.py --help
AVVIA.cmd stato
AVVIA.cmd menu
```

On Linux/macOS:

```sh
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python app/statuti.py --help
.venv/bin/python app/statuti.py stato
```

The `stato` command initializes a local empty archive without accessing the network. By default, generated data is saved in `Dati/`, which is excluded from version control. Use `--archivio PATH` before the subcommand to choose a separate location. To run offline tests, use the environment's Python executable with `-m unittest discover -s tests -v`.

## Responsible use and limitations

This is an independent, unofficial project. Check the portal's current access and reuse rules and applicable data protection obligations before retrieval, reuse or redistribution. Public availability is not blanket permission for bulk collection or republication. Keep requests limited, respect server pauses and challenges, and stop if access is restricted. Do not publish downloaded statutes or personal data in this repository. No historical sample, bundled runtime, vendor libraries or local database is distributed here. The optional historical sample import requires a trusted local sample and index and is not needed for a fresh installation.

The current version is experimental. Offline smoke tests cover local initialization, export, classification and PDF inspection; live portal compatibility, national-scale operation and Windows execution have not been independently tested for this public snapshot. Dependency pins reflect the offline test environment, not a security certification.

## Roadmap

- Improve reliability, automated testing and documentation.
- Develop reusable document extraction and statutory clause classification tools.
- Explore guided statute drafting and validation for nonprofit professionals.

Clause classification, AI-assisted drafting and legal compliance checking are planned, not implemented in this snapshot. No adoption metrics are currently claimed.

## Contributing

Issues, reproducible bug reports, documentation improvements and code contributions are welcome. Use synthetic data for examples and tests. Do not include private documents or identifiers in issues or pull requests.

## License

MIT (see the LICENSE file in the repository). Third-party dependencies retain their own licenses.
