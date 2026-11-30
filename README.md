# Plastics Chemicals in Fruits and Vegetables: Research Data and Analysis Code

## 1. Project Overview

This repository provides the research datasets and Python scripts supporting the study entitled:

**Plastics and Chemicals in Fruits and Vegetables: Quantifying Research Imbalances and Gaps between Experimental and Field Exposures**

The study synthesized 7,837 records from 180 studies on fruit and vegetable crops and incorporated measured plastic pollutant occurrence data from 79 agricultural soil studies.

The research evaluated experimental dose–response relationships, compared laboratory exposure doses with agricultural soil concentrations, assessed cross-study predictive performance, and examined gaps in evidence linking crop contamination to human dietary exposure.

This repository contains four research datasets and Python scripts for literature data extraction, data cleaning, field microplastic mass estimation, and statistical analyses.

## 2. Repository Structure

The repository includes the following datasets and analysis scripts.

### 2.1 Research Datasets

The four Excel datasets are stored in the `Supplementary Data` folder.

**Data S1. Database of plastic pollution in fruits and vegetables.xlsx**

Database of plastic pollution in fruits and vegetables, including study characteristics, experimental conditions, contaminant properties, and reported outcomes.

**Data S2. Database of plastic occurrence in agricultural soils.xlsx**

Database of measured plastic pollutant occurrence in agricultural soils.

**Data S3. Morphology-based field microplastic mass estimates.xlsx**

Source data, calculation parameters, and morphology-based estimates of field microplastic mass concentrations.

**Data S4. Dataset for plant response analyses.xlsx**

Treatment–control comparisons and derived data used for plant response and dose–response analyses. The workbook also includes the study-level ΣPAE field-reference calculation used in the plant-response analyses.

### 2.2 Literature Data Extraction

**Extract Json-Fruit and Vegetable Database.py**

Extracts structured study information and experimental results from fruit and vegetable research publications using a Python-based, large language model-assisted workflow.

**Extract Json-Agricultural Soil Occurrence.py**

Extracts structured information on plastic pollutant occurrence in agricultural soils using a corresponding extraction workflow.

### 2.3 Data Cleaning and Database Construction

**Clean Data-Fruit and Vegetable Database.py**

Processes extracted JSONL records, constructs structured Excel databases, and generates data quality-control summaries for fruit and vegetable studies.

**Clean Data-Agricultural Soil Occurrence Database.py**

Processes extracted JSONL records, constructs agricultural soil occurrence databases, and generates data quality-control summaries.

### 2.4 Statistical Analysis and Figure Reproduction

**Fig3b Field Microplastic Mass Estimation.py**

Recalculates morphology-based field microplastic mass estimates and study-level concentration percentiles used in Figure 3b. The script reads Data S3 from the `Supplementary Data` folder by default.

**Fig4a Dose Determinants SHAP.py**

Performs CatBoost regression and SHAP-based analysis of factors associated with experimental dose selection for Figure 4a.

**Fig5cd Nanoplastic Inclusive Analysis.py**

Performs nanoplastic-inclusive variance attribution and cross-validation analyses for Figures 5c and 5d.

**Fig6 Compute Bins MixedLM.py**

Recalculates field-reference dose categories, fits linear mixed-effects models, and evaluates experimental design coverage for Figure 6.

## 3. Software and Dependencies

The data extraction and processing workflows were implemented in Python.

The scripts use relevant Python packages, including:

- pandas
- NumPy
- openpyxl
- PyMuPDF
- requests
- python-dotenv
- CatBoost
- scikit-learn
- statsmodels

Additional package requirements may vary depending on the script.

The literature extraction scripts use the DeepSeek API (model identifier: deepseek-flash) for AI-assisted structured data extraction.

## 4. Reproducibility and Data Quality Control

The computational workflow consists of four main stages:

1. Literature data extraction.
2. Structured data processing and cleaning.
3. Database construction and quality control.
4. Statistical analysis and figure-related calculations.

All AI-assisted extraction outputs were manually checked against the original publications at the individual-field level.

The verification covered study metadata, experimental conditions, contaminant characteristics, exposure information, sampling details, and reported outcomes.

Automated checks were also applied to assess data integrity, field completeness, potential duplication, and unit consistency.

The four datasets provided in the `Supplementary Data` folder correspond to Data S1–S4 in the associated manuscript.

The statistical analysis scripts provide computational procedures for recalculating selected results and checking the corresponding analytical outputs.

## 5. Running the Scripts

Users should prepare the corresponding input files before running each script. Run the commands below from the repository root.

For Figure 3b, the script automatically reads:

`Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx`

Run:

```bash
python "Fig3b Field Microplastic Mass Estimation.py"
```

An alternative input path and output directory can be supplied:

```bash
python "Fig3b Field Microplastic Mass Estimation.py" --input "Supplementary Data/Data S3-Morphology-based field microplastic mass estimates.xlsx" --outdir "Fig3b_recalculated"
```

The literature extraction scripts require original PDF publications, the relevant field definitions, and a valid DeepSeek API key.

The data cleaning scripts require the corresponding extracted JSONL files and field definitions.

The other statistical analysis scripts require their respective input datasets or analysis workbooks. API credentials should be configured through environment variables. API keys and other sensitive credentials should never be committed to this repository.

## 6. Data Availability

All four research datasets (Data S1–S4) and the Python scripts supporting data extraction, processing, and statistical analyses are publicly available in this repository.

The four datasets are also provided as Supporting Information accompanying the manuscript.
