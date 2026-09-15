# Content-Driven Virtual-Carrier Watermarking

This repository provides the implementation code and data files accompanying the paper **Content-Driven Virtual-Carrier Watermarking for Scientific Tabular Data**, supporting watermark construction, extraction, and leakage tracing for scientific tabular data.

The method constructs reproducible virtual binary carriers from cell content, matches watermark bits encoded from user and dataset identifiers with existing bits in the carriers, and records the selected positions in an external mapping file. During recovery, content-based matching collects bit evidence from surviving cells, normalized mutual information (NMI) is used to analyze inter-field dependencies, and reliability-weighted voting recovers the user and dataset identifiers.

## Project Structure

| Path | Description |
| --- | --- |
| `code/watermark.py` | Watermarking algorithm implementation and command-line entry point |
| `code/__init__.py` | Python package initialization file |
| `code/requirements.txt` | Runtime dependencies |
| `data/Nb-Si基合金高温压缩试验数据_.xlsx` | High-temperature compression test data for Nb-Si-based alloys |
| `README.md` | Project overview and usage instructions |

## Environment and Installation

**Python 3.12** is recommended. The main dependencies are NumPy, pandas, and openpyxl. Refer to `code/requirements.txt` for the specific versions.

Install the dependencies from the project root directory:

```bash
python -m pip install -r code/requirements.txt
```

After installation, enter the code directory:

```bash
cd code
```

The commands below use `python -m watermark` to run the program and are executed from the `code/` directory containing `watermark.py`.

## Usage

### 1. Watermark Construction

```bash
python -m watermark embed data2.0.xlsx user_001 data2.0
```

The arguments are as follows:

| Argument | Meaning |
| --- | --- |
| `embed` | Perform watermark construction |
| `data2.0.xlsx` | Input table file; replace with the actual filename |
| `user_001` | User identifier; replace with the actual user identifier |
| `data2.0` | Dataset identifier; replace with the actual dataset identifier |

The watermark content is formed by joining the user and dataset identifiers with `||` and encoding the result as a UTF-8 bit sequence. The watermark text for the command above is `user_001||data2.0`.

### 2. Watermark Extraction

```bash
python -m watermark extract data2.0_watermarked.xlsx --evidence evidence.json
```

The program reads MappingID from zero-width characters in the inspected file, locates and verifies the mapping file using the evidence record, and then recovers the watermark from the table content.

Here, `data2.0_watermarked.xlsx` is the table to be inspected, and `--evidence` specifies the corresponding evidence record file. To inspect another file, replace the input file path with the actual path.
