# Plastics Chemicals in Fruits and Vegetables: Research Data and Analysis Code

## 1. Project overview

This repository provides the research datasets and Python scripts supporting the study:

**Plastics and Chemicals in Fruits and Vegetables: Quantifying Research Imbalances and Gaps between Experimental and Field Exposures**

The study synthesized 7,837 records from 180 fruit and vegetable studies and incorporated plastic-pollutant occurrence data from 79 agricultural-soil studies. The analyses examined experimental dose selection, field-reference comparisons, plant responses, cross-study prediction, and gaps in evidence linking crop contamination to dietary exposure.

## 2. Repository structure

### 2.1 Supplementary datasets

The four Excel datasets are stored in the `Supplementary Data/` folder.

- **Data S1.** `Supplementary Data/Data S1-Database of plastic pollution in fruits and vegetables.xlsx`  
  Database of study characteristics, experimental conditions, contaminant properties, and reported outcomes for fruit and vegetable studies.

- **Data S2.** `Supplementary Data/Data S2-Database of plastic occurrence in agricultural soils.xlsx`  
  Database of plastic-pollutant occurrence measurements in agricultural soils.

- **Data S3.** `Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx`  
  Particle-size-bin inputs, geometric assumptions, condition-level calculations, study-level estimates, and field-reference statistics for morphology-based microplastic mass estimation.

- **Data S4.** `Supplementary Data/Data S4-Dataset for plant response analyses.xlsx`  
  Treatment-control comparisons, dose-design records, model inputs, analysis results, and the study-level ΣPAE field-reference calculation used in the plant-response analyses.

### 2.2 Literature extraction and database construction

The following scripts support the literature extraction and database-construction workflow:

- `Extract Json-Fruit and Vegetable Database.py`  
  Extracts structured study information and experimental results from fruit and vegetable publications using an LLM-assisted workflow.

- `Clean Data-Fruit and Vegetable Database.py`  
  Processes extracted JSONL records, constructs the fruit and vegetable database, and generates data-quality-control summaries.

- `Extract Json-Agricultural Soil Occurrence.py`  
  Extracts structured information on plastic-pollutant occurrence in agricultural soils.

- `Clean Data-Agricultural Soil Occurrence Database.py`  
  Processes extracted soil-occurrence JSONL records, constructs the agricultural-soil database, and generates data-quality-control summaries.

### 2.3 Statistical analysis and figure-related calculations

- `Fig3b Field Microplastic Mass Estimation.py`  
  Recalculates morphology-based particle mass contributions from Data S3, aggregates particle-size bins to sampling-condition level, calculates one median per study, and reproduces the study-level P10, P50, and P90.

- `Fig4a Dose Determinants SHAP.py`  
  Performs CatBoost regression and out-of-fold SHAP analysis of factors associated with experimental-dose selection for Figure 4a. The analysis uses 286 records from 86 studies and 10 repeats of study-grouped fivefold cross-validation.

- `Fig5cd Nanoplastic Inclusive Analysis.py`  
  Performs nanoplastic-inclusive within-study variance attribution and cross-validation analyses for Figures 5c and 5d.

- `Fig6 Compute Bins MixedLM.py`  
  Recalculates field-reference dose categories, fits study-random-intercept linear mixed-effects models, and evaluates experimental design coverage for Figure 6.

## 3. Software and dependencies

The workflows were implemented in Python. Relevant packages include:

- pandas
- NumPy
- openpyxl
- PyMuPDF
- requests
- python-dotenv
- CatBoost
- scikit-learn
- statsmodels

The literature-extraction scripts use the DeepSeek API (model identifier: `deepseek-flash`) for AI-assisted structured extraction. Package requirements vary by script.

## 4. Reproducibility and data quality control

The computational workflow comprises four stages:

1. Literature data extraction.
2. Structured data processing and cleaning.
3. Database construction and quality control.
4. Statistical analysis and figure-related calculations.

AI-assisted extraction outputs were manually checked against the original publications at the individual-field level. Automated checks were also applied to assess data integrity, field completeness, potential duplication, unit consistency, and database relationships.

The four Excel datasets in `Supplementary Data/` correspond to Data S1–S4 in the Supporting Information. The analysis scripts provide computational procedures for recalculating selected results and checking the corresponding analytical outputs.

## 5. Running the scripts

Run commands from the repository root unless otherwise specified.

### Figure 3b: morphology-based field microplastic mass estimation

The script automatically reads:

`Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx`

Run:

```bash
python "Fig3b Field Microplastic Mass Estimation.py"
```

An alternative input path and output directory can be supplied:

```bash
python "Fig3b Field Microplastic Mass Estimation.py" --input "Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx" --outdir "Fig3b_recalculated"
```

The script checks the recalculated particle-bin contributions, 41 condition-level estimates, 13 study-level medians, and P10/P50/P90 against Data S3. Recalculated CSV files are written to `Fig3b_recalculated/` by default.

### Other analysis scripts

The statistical scripts require their corresponding analysis inputs. Supply the input workbook or CSV using the command-line arguments documented in each script. The literature-extraction scripts require the original PDF publications, the relevant field definitions, and a valid API key. API credentials should be configured through environment variables and must not be committed to the repository.

## 6. Data availability

Data S1–S4 and the Python scripts supporting literature extraction, data processing, and statistical analyses are publicly available in this repository. The four datasets are also provided as Supporting Information accompanying the manuscript.
