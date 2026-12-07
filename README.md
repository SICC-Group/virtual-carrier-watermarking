# Content-Driven Virtual-Carrier Watermarking

This repository provides the implementation code and data files accompanying the paper **Content-Driven Virtual-Carrier Watermarking for Scientific Tabular Data**, supporting watermark construction, extraction, and leakage tracing for scientific tabular data.

The method constructs reproducible virtual binary carriers from cell content, matches watermark bits encoded from user and dataset identifiers with existing bits in the carriers, and records the selected positions in an external mapping file. During recovery, content-based matching collects bit evidence from surviving cells, normalized mutual information (NMI) is used to analyze inter-field dependencies, and reliability-weighted voting recovers the user and dataset identifiers.

## Project Structure

| Path | Description |
| --- | --- |
| `code/watermark.py` | Watermarking algorithm implementation and command-line entry point |
| `code/__init__.py` | Python package initialization file |
| `code/requirements.txt` | Runtime dependencies |
| `data/Nb-Si-Based_Alloy_High-Temperature_Compression_Test_Data.xlsx` | High-temperature compression test data for Nb-Si-based alloys |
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

## Experimental Settings

### 1. Datasets

The original experiments use materials science data. **The newly added environmental science dataset is evaluated using the same watermarking implementation and attack protocol.** The new experimental results are reported in the supplementary experimental results section below.

| Attribute | Materials Dataset | Air-Quality Dataset |
|---|---|---|
| Domain | Materials science | Environmental science |
| Data content | High-temperature compression tests of Nb-Si-based alloys | Hourly air-quality and meteorological observations |
| **Number of records used in the experiments** | 2,000 | 2,000 |
| **Number of fields** | 26 | 18 |

#### 1.1 Materials Dataset

The original workbook (`Nb-Si-Based_Alloy_High-Temperature_Compression_Test_Data.xlsx`) contains **56,469 data records and 26 fields organized under a two-level header**. The experimental subset consists of **the first 2,000 data records in their original order (Excel rows 3–2002), retaining both header rows and all 26 fields**.

| Top-Level Category | Fields | Count |
|---|---|---:|
| Basic information | Data source type; data provider; materials data title; material name; material category; material subcategory; matrix element | 7 |
| Chemical composition | Nb, Ti, Si, Cr, Al, Hf, Mo, V, Zr (wt%) | 9 |
| Properties | Cylindrical specimen dimensions (mm); elapsed time (s); strain; stress (MPa) | 4 |
| Processing | Alloy preparation process | 1 |
| Other experimental conditions | Temperature (°C); strain rate; compression amount (%) | 3 |
| Data acquisition information | Data owner; data creation time | 2 |
| **Total** | | **26** |

#### 1.2 Air-Quality Dataset

The second workbook (`Air_Quality_Monitoring_Data_2013.03.01.xlsx`) contains **2,000 hourly records** from the Wanshouxigong monitoring station in Beijing, covering March 1, 2013, at 00:00 through May 23, 2013, at 07:00.

Its data structure corresponds to the [Beijing Multi-Site Air Quality dataset](https://archive.ics.uci.edu/dataset/501/beijing+multi+site+air+quality+data) in the UCI Machine Learning Repository.

| Category | Fields | Count |
|---|---|---:|
| Record identifier | No | 1 |
| Time | year, month, day, hour | 4 |
| Air pollutants | PM2.5, PM10, SO2, NO2, CO, O3 | 6 |
| Meteorological measurements | TEMP, PRES, DEWP, RAIN, WSPM | 5 |
| Wind direction | wd | 1 |
| Monitoring station | station | 1 |
| **Total** | | **18** |

### 2. Watermark and MappingID

#### 2.1 UID–DID Watermark

The original watermark is formed by concatenating **the user identifier (UID) and dataset identifier (DID), separated by `||`. Each UTF-8 byte is encoded as eight bits.**

| Parameter | Default Experimental Setting |
|---|---|
| UID | `user_001` |
| DID | `data2.0` |
| Watermark text | `user_001\|\|data2.0` |
| Encoding | UTF-8 |
| Length | **17 bytes (136 bits)** |


#### 2.2 MappingID

**The MappingID identifies the external watermark mapping and is distinct from the UID–DID watermark.**

| Parameter | Setting |
|---|---|
| Identifier character set | `0123456789abcdef` |
| Identifier length | **8 hexadecimal characters** |
| Encoding | **Convert UTF-8 bytes into 64 bits** |
| Zero-width character representing 0 | U+200C |
| Zero-width character representing 1 | U+200D |
| Redundancy scheme | **One complete MappingID is embedded in each eligible data row** |
| Embedding position | **One eligible non-missing cell is selected per row, with copies distributed evenly across columns** |

The MappingID is generated using **a cryptographically secure random generator, and its uniqueness is checked against the evidence registry**. For each eligible data row, the algorithm selects **a candidate field with the fewest previously embedded copies; ties are resolved using a keyed pseudorandom hash.** The encoded identifier is appended to the selected cell.

### 3. Virtual Carrier Encoding

The watermarking implementation **automatically infers field types and constructs internal virtual binary carriers**.

| Type | Normalization and Encoding |
|---|---|
| Numeric | Normalize to a decimal representation (six decimal places by default, using `ROUND_HALF_UP`), then encode each digit or symbol using a **six-bit constant-weight code** |
| Datetime | Convert to a **Unix timestamp in seconds**, then encode using the same constant-weight code |
| Short text | Apply **Unicode NFKC normalization, hyphen and whitespace normalization, and lowercase conversion**, followed by UTF-8 binary encoding |
| Long text | By default, divide the normalized text into **non-overlapping local four-character tokens**, then encode each token using UTF-8 |
| Missing value | Encode the internal marker **`__MISSING__`** using UTF-8 |

The numeric constant-weight coding table is as follows:

| Symbol | Code | Symbol | Code |
|---|---|---|---|
| 0 | `000111` | 7 | `011001` |
| 1 | `001011` | 8 | `011010` |
| 2 | `001101` | 9 | `011100` |
| 3 | `001110` | - | `100011` |
| 4 | `010011` | . | `100101` |
| 5 | `010101` | + | `100110` |
| 6 | `010110` | | |

**Each code contains exactly three 1s and three 0s.** The virtual carrier code is obtained by concatenating the codes in symbol order.

### 4. Content-Based Mapping and Recovery

For a carrier with type `T`, normalized content `v`, and occurrence count `j`, the implementation computes:

- **`H_base = HMAC-SHA256(K, T || v)`**
- **`H_cell = HMAC-SHA256(K, T || v || j)`**
- **`i = (int(H_base, 16) + j) mod L`**

Here, **`K` is the secret key**, `L` is the watermark bit length, and `||` denotes the actual separator used. The occurrence count starts at 1 and is maintained separately for each combination of field, carrier type, and normalized content.

For each eligible carrier, the algorithm **finds positions in the virtual carrier code that match the watermark bit at index `i`** and deterministically selects one position using `int(H_cell, 16) mod number_of_matching_positions`. Carriers with no matching position are skipped. **The external mapping records the content hash and the zero-based bit position in the virtual carrier:**

```text
[cell_hash, virtual_bit_position]
```

The default configuration stores **the complete 64-character hexadecimal hash** and imposes no limit on the number of mapping records per watermark bit. When long text is split into tokens, a single cell can contribute multiple carriers.

During recovery, the algorithm reconstructs the virtual carriers, **matches their content hashes against verified mapping records**, checks the recorded positions, and accumulates the observed bits. **Watermark indices and field categories are recalculated from the available table.** Each bit is determined by the bit value with the greater total voting weight; **if evidence is missing or voting scores are tied, the bit is marked as undetermined (`?`).**

### 5. NMI-Based Field Classification

Field classification combines statistical profiling with normalized mutual information (NMI). **NMI is used to identify core associated fields rather than being used directly as a numerical voting weight.**

1. Profile each field statistically based on its missing-value ratio, distinct-value ratio, entropy, and inferred data type.
2. Exclude constant fields, fields with high missing-value ratios, long-text fields, and high-cardinality fields from the candidate graph used to identify core fields; **these fields can still contribute watermark evidence.**
3. Discretize candidate numeric and datetime fields using at most ten bins, with equal-frequency binning preferred. Compute pairwise NMI as **`I(X;Y) / sqrt(H(X) H(Y))`**, returning 0 if either field has zero entropy.
4. Construct an association graph by connecting candidate fields whose NMI reaches a predefined or dynamically determined threshold. Select the highest-scoring connected component containing at least two fields, according to the criteria for connected component size, number of combinations, repeated-row coverage, and balance in `evaluate_component()`.
5. **Assign all fields the voting weights corresponding to their respective categories.**

| Field Category | Definition | Voting Weight |
|---|---|---|
| **Core fields** | Fields in the selected NMI-associated connected component | `w1` |
| **Secondary fields** | Remaining non-core fields other than low-information fields | `w2` |
| **Low-information fields** | Constant fields or fields with high missing-value ratios | `w3` |

**The weights satisfy `w1 > w2 > w3 > 0`. All valid evidence participates in voting.**

### 6. Attack Implementation

All seven attack scripts operate on the active worksheet of a watermarked XLSX file. Eligible data rows, columns, and cells are identified based on non-empty values outside the specified header region. **Each attack is applied to a fresh copy of the unattacked watermarked table.**

| Attack Type | Default Attack Rates (%) | Implementation |
|---|---|---|
| Row deletion | 70, 80, 90, 95, 96, 97, 98, 99 | Randomly delete eligible data rows |
| Column deletion | 50, 60, 70, 80, 90, 95 | Randomly delete eligible data columns |
| Cell content tampering | 50, 60, 70, 80, 90, 95 | Randomly select and modify non-empty data cells |
| Double mixed attack | 50, 60, 70, 80, 90, 95 | Delete rows first, then tamper with cell content |
| Triple mixed attack | 50, 60, 70, 80, 90, 95 | Perform row deletion, column deletion, and cell content tampering in sequence |
| Row reordering | Not rate-controlled | Randomly permute complete eligible data rows |
| Column reordering | Not rate-controlled | Randomly permute eligible data columns within top-level merged header groups |

#### 6.1 Cell Content Tampering

Uniformly select `round(r × N)` cells from the currently eligible non-empty cells, where `N` is their total number. **Remove zero-width characters and leading and trailing whitespace from the selected cells before processing.** Cells that can be parsed as numeric values are processed numerically, while the other cells undergo text modification.

For numeric tampering, **uniformly sample a perturbation magnitude from `[0, max_delta)`**, randomly select a positive or negative sign, and round the result to four decimal places.

| Absolute Numeric Value | `max_delta` |
|---|---:|
| Greater than or equal to 1,000 | 0.2 |
| Greater than or equal to 10 and less than 1,000 | 0.05 |
| Greater than or equal to 1 and less than 10 | 0.01 |
| Greater than 0 and less than 1 | 0.001 |
| 0 | Numeric value unchanged |

For each text cell, **randomly select one of the following five operations with equal probability**:

| Operation | Rule |
|---|---|
| Append space | Append one space at the end |
| Change case | Standalone tampering attack: randomly convert to lowercase or uppercase; mixed attacks: convert to lowercase or retain the case of the visible text |
| Truncation | Remove the last two characters; clear the string if its length is at most two characters |
| Insert comma | Insert a comma after the first character |
| Random replacement | Replace with a string consisting of `ERR_` followed by eight pseudorandom uppercase hexadecimal characters |


### 7. Experimental Protocol

| Parameter | Default Setting |
|---|---|
| Repetitions | **100 repetitions per attack rate; 100 random permutations for reordering attacks that are not rate-controlled** |
| Watermark generation | Once per execution of an attack script |
| Result reporting | **Per-trial CSV and aggregated results** |

#### 7.1 End-to-End Watermark Recovery

**The experiments automatically extract MappingID candidates from zero-width characters in the attacked table. The selected MappingID is used to retrieve the corresponding external mapping file.** After integrity verification, the surviving cell content is used to reconstruct virtual carriers and match mapping records, and **the original UID–DID watermark is recovered through weighted voting.**

The mapping file is verified by **recomputing its SHA-256 digest and comparing it with the trusted evidence record**.

### 8. Evaluation Metrics

| Metric | Definition |
|---|---|
| **Bit Accuracy (BA)** | The proportion of correctly recovered watermark bits relative to the total number of original watermark bits; **incorrect and undetermined bits are both treated as recovery failures.** |
| **Character Accuracy (CA)** | The proportion of correctly recovered characters; a character cannot be matched completely if its corresponding encoded block contains undetermined bits |
| **Exact Match Rate (EMR)** | The proportion of trials in which the complete recovered bit sequence exactly matches the original watermark bit sequence |
| **Evidence Retention (ER)** | The number of valid voting observations after the attack divided by the number of valid voting observations in the unattacked baseline extraction |
| **Covered bits** | The number of watermark bit positions with at least one valid observation |
| **Missing bits** | The number of bit positions with no observed evidence |
| **Tied bits** | The number of bit positions with observed evidence but equal weighted voting scores |

**The results of repeated trials under each attack condition are averaged.**

### 9. Experimental Results on the Air-Quality Dataset


To verify the applicability of the proposed method to tabular data from different scientific domains, this section conducts **supplementary experiments on the air-quality dataset containing 2,000 records and 18 fields** and compares the results with those of the original materials dataset (2,000 records and 26 fields). **Experiments are repeated 100 times at each attack rate.** The results below are the provided aggregated experimental values, expressed as percentages.

#### 9.1 Robustness Against Deletion and Content Tampering Attacks

Figure 1 compares the **bit accuracy (BA) and evidence retention (ER) of the two datasets** under row deletion, cell content tampering, double mixed attacks, column deletion, and triple mixed attacks.

![Comparison of BA and ER on two scientific datasets under five attacks](cross_dataset_robustness.png)

**Figure 1. Comparison of watermark recovery performance on the materials and air-quality datasets under different attack conditions.** The horizontal axis represents the attack rates set in each experiment, and the vertical axis represents BA and ER; solid and dashed lines represent the materials and air-quality datasets, respectively. Curves with identical values may overlap.

#### 9.2 Robustness Against Reordering Attacks

| Attack Type | Dataset | Mean Moved Ratio (%) | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---|---|---:|---:|---:|---:|---:|
| Row reordering | Materials dataset | 99.95 | 100.00 | 100.00 | 100.00 | 100.00 |
| Row reordering | Air-quality dataset | 99.95 | 100.00 | 100.00 | 100.00 | 100.00 |
| Column reordering | Materials dataset | 84.12 | 100.00 | 100.00 | 100.00 | 100.00 |
| Column reordering | Air-quality dataset | 94.56 | 100.00 | 100.00 | 100.00 | 100.00 |


#### 9.3 Complete Experimental Results on the Air-Quality Dataset

The following tables report **all aggregated CA, BA, EMR, and ER results** for the five types of rate-controlled attacks. The reordering attack results are presented in Section 9.2.

<details>
<summary>Table 1. Row deletion results</summary>

| Attack Rate (%) | Repetitions | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---:|---:|---:|---:|---:|---:|
| 70 | 100 | 100.00 | 100.00 | 100.00 | 30.00 |
| 80 | 100 | 100.00 | 100.00 | 100.00 | 20.00 |
| 90 | 100 | 100.00 | 100.00 | 100.00 | 10.00 |
| 95 | 100 | 100.00 | 100.00 | 100.00 | 5.00 |
| 96 | 100 | 99.88 | 99.99 | 98.00 | 4.00 |
| 97 | 100 | 96.12 | 99.50 | 50.00 | 3.00 |
| 98 | 100 | 86.53 | 97.84 | 2.00 | 2.00 |
| 99 | 100 | 45.29 | 87.01 | 0.00 | 1.00 |

</details>

<details>
<summary>Table 2. Cell content tampering results</summary>

| Attack Rate (%) | Repetitions | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---:|---:|---:|---:|---:|---:|
| 50 | 100 | 100.00 | 100.00 | 100.00 | 55.99 |
| 60 | 100 | 100.00 | 100.00 | 100.00 | 47.16 |
| 70 | 100 | 100.00 | 100.00 | 100.00 | 38.31 |
| 80 | 100 | 100.00 | 100.00 | 100.00 | 29.46 |
| 90 | 100 | 100.00 | 100.00 | 100.00 | 20.60 |
| 95 | 100 | 100.00 | 100.00 | 100.00 | 16.18 |

</details>

<details>
<summary>Table 3. Double mixed attack results</summary>

| Attack Rate (%) | Repetitions | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---:|---:|---:|---:|---:|---:|
| 50 | 100 | 100.00 | 100.00 | 100.00 | 28.02 |
| 60 | 100 | 100.00 | 100.00 | 100.00 | 18.90 |
| 70 | 100 | 100.00 | 100.00 | 100.00 | 11.54 |
| 80 | 100 | 100.00 | 100.00 | 100.00 | 5.94 |
| 90 | 100 | 100.00 | 100.00 | 100.00 | 2.08 |
| 95 | 100 | 74.71 | 91.98 | 0.00 | 0.82 |

</details>

<details>
<summary>Table 4. Column deletion results</summary>

| Attack Rate (%) | Repetitions | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---:|---:|---:|---:|---:|---:|
| 50 | 100 | 100.00 | 100.00 | 100.00 | 50.00 |
| 60 | 100 | 100.00 | 100.00 | 100.00 | 38.89 |
| 70 | 100 | 100.00 | 100.00 | 100.00 | 27.78 |
| 80 | 100 | 100.00 | 100.00 | 100.00 | 22.22 |
| 90 | 100 | 100.00 | 100.00 | 100.00 | 11.11 |
| 95 | 100 | 100.00 | 100.00 | 100.00 | 5.53 |

</details>

<details>
<summary>Table 5. Triple mixed attack results</summary>

| Attack Rate (%) | Repetitions | CA (%) | **BA (%)** | **EMR (%)** | **ER (%)** |
|---:|---:|---:|---:|---:|---:|
| 50 | 100 | 100.00 | 100.00 | 100.00 | 13.97 |
| 60 | 100 | 100.00 | 100.00 | 100.00 | 7.32 |
| 70 | 100 | 99.29 | 99.89 | 92.00 | 3.28 |
| 80 | 100 | 77.35 | 94.79 | 40.00 | 1.33 |
| 90 | 100 | 18.24 | 40.87 | 9.00 | 0.21 |
| 95 | 100 | 3.71 | 10.23 | 0.00 | 0.04 |

</details>

#### 9.4 Cross-Dataset Experimental Results Analysis

**Robustness against individual attacks.** On both datasets, **BA and EMR reach 100%** under all tested conditions with row deletion rates up to 95%, cell content tampering rates up to 95%, and column deletion rates up to 95%. On the air-quality dataset, **ER is 16.18% and 5.53% under 95% cell content tampering and 95% column deletion, respectively, yet the watermark can still be recovered completely.** This indicates that the retained redundant watermark evidence supports recovery of the original watermark in the tested heterogeneous scientific tables.

**Robustness against mixed attacks.** On the air-quality dataset, **complete watermark recovery is achieved under all tested double mixed attack conditions at rates up to 90%, with an ER of only 2.08% at the 90% attack rate.** When the double mixed attack rate increases to 95%, **BA decreases to 91.98% and EMR is 0%.** Both datasets achieve complete watermark recovery at triple mixed attack rates of 50% and 60%; recovery performance gradually declines at higher attack rates. On the air-quality dataset, **BA is 40.87% and 10.23% under 90% and 95% triple mixed attacks, respectively, with corresponding ER values of 0.21% and 0.04%.**

**Robustness against reordering attacks.** The mean moved ratios of rows and columns in the air-quality dataset are **99.95% and 94.56%, respectively, and CA, BA, EMR, and ER are all 100% in both experiments.** The materials dataset also maintains complete watermark recovery under the corresponding reordering conditions. This supports the robustness of the proposed content-based watermark mapping mechanism against the tested changes in row and column positions.

**Differences and limitations under extreme attacks.** The following table compares BA on the two datasets under selected high-intensity attack conditions.

| Attack Condition | Materials Dataset BA (%) | Air-Quality Dataset BA (%) | Difference (Percentage Points, Air Quality − Materials) |
|---|---:|---:|---:|
| 98% row deletion | 100.00 | 97.84 | -2.16 |
| 99% row deletion | 96.88 | 87.01 | -9.87 |
| 95% double mixed attack | 99.99 | 91.98 | -8.01 |
| 70% triple mixed attack | 100.00 | 99.89 | -0.11 |
| 80% triple mixed attack | 99.79 | 94.79 | -5.00 |
| **90% triple mixed attack** | 71.49 | 40.87 | -30.62 |
| **95% triple mixed attack** | 13.29 | 10.23 | -3.06 |

The two datasets have the same number of records, but the air-quality dataset contains 18 fields and the materials dataset contains 26 fields. Their potential numbers of carriers, value distributions, and coverage of valid watermark evidence may differ. **Under extreme attacks, sparse evidence may prevent some watermark bits from being recovered.**

Overall, the supplementary experiments show that the proposed method exhibits strong watermark recovery robustness on the tested materials science and environmental science tables, particularly under individual and reordering attacks; **the decline in recovery performance under extreme mixed attacks also reflects the limitations when valid evidence is severely depleted.**


### 10. Experimental Results on Mapping File Tampering

#### 10.1 Experimental Objective and Settings

To verify the integrity protection capability of the external mapping file, **mapping file tampering experiments are conducted on the materials and air-quality datasets, respectively.**

Eight experimental conditions are set: **0% (no tampering), tampering with only one record, 1%, 5%, 10%, 25%, 50%, and 100%**. For rate-controlled tampering, randomly select the specified proportion of mapping records without replacement and **increment the virtual carrier bit position of each selected record by 1.** For single-record tampering, **randomly select only one mapping record per trial and apply the same modification.** Under the 0% condition, directly copy the original mapping file without changing its byte content. All attacks are based on independent copies of the original mapping file.


In addition to CA, BA, EMR, and ER defined in Section 8, this experiment uses the **Integrity Rejection Rate (IRR) as its primary evaluation metric**, namely, the proportion of trials in which the program determines that recovery is rejected due to integrity verification among all trials under the corresponding condition. **The 0% condition is used to examine whether an intact mapping file is incorrectly rejected.**

#### 10.2 Experimental Results

**Table 6. Integrity detection and watermark recovery results on the two datasets under mapping file tampering conditions.**

The aggregated metrics of the materials dataset and the air-quality dataset are **identical under all eight experimental conditions** and are therefore presented together below. The values in each row apply separately to both datasets and are not averages across the two datasets.

| Tampering Condition | **IRR (%)** | CA (%) | BA (%) | EMR (%) | ER (%) |
|---|---:|---:|---:|---:|---:|
| **0% (no tampering)** | 0.00 | 100.00 | 100.00 | 100.00 | 100.00 |
| **Tampering with only one record** | **100.00** | 0.00 | 0.00 | 0.00 | 0.00 |
| 1% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |
| 5% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |
| 10% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |
| 25% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |
| 50% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |
| 100% | 100.00 | 0.00 | 0.00 | 0.00 | 0.00 |

#### 10.3 Experimental Results Analysis

**Validity of intact mapping files.** When the mapping file is not tampered with, both datasets have **an integrity rejection rate of 0%, while CA, BA, EMR, and ER are all 100%.** This indicates that, in this experiment, intact mapping files pass integrity verification and support complete recovery of the original watermark.

**Mapping file tampering detection capability.** From tampering with only one record to tampering with all mapping records, **both datasets achieve an integrity rejection rate of 100% under all tested tampering conditions.** In particular, **even when only one record is modified, the system can detect the change in the mapping file and reject its use.** This indicates that, **provided the originally registered hash is trusted and remains unchanged**, the integrity verification mechanism can identify the tested degrees of mapping file tampering and performs consistently on both datasets.
