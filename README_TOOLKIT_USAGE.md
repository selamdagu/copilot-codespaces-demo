# Malaria RDT Diagnostic Performance Analysis Toolkit

## Overview

This is an automated Excel data analysis toolkit for evaluating the diagnostic performance of pfLDH/pvLDH-based Rapid Diagnostic Tests (RDT) in response to pfhrp2 gene deletion in Ethiopia. The toolkit generates comprehensive tables and figures for multicenter diagnostic studies.

## Study Information

- **Title**: Evaluation of Diagnostic performance of pfLDH/pvLDH based RDT selected in response to pfhrp2 gene deletion in Ethiopia: Multicenter study
- **Sites**: 6 sentinel sites (Mizan, Abol, Hamusit, Legehare, Abiadi, Assossa)
- **Sample Size**: 5,343 patient records
- **Seasons**: Major and Minor Transmission Seasons
- **Patient Groups**: Symptomatic vs Asymptomatic
- **Levels**: Community vs Health Center/Facility Level

## Features

The toolkit automatically generates:

### 1. Descriptive Statistics
- Overall sample characteristics (demographics, age, sex)
- Distribution by site, season, level, and patient type
- Age group distribution
- Test positivity rates
- Gene deletion status summary

### 2. Diagnostic Performance Metrics
- Sensitivity with 95% Confidence Intervals
- Specificity with 95% Confidence Intervals
- Positive Predictive Value (PPV) with 95% CI
- Negative Predictive Value (NPV) with 95% CI
- Accuracy with 95% CI
- Confusion matrices (TP, TN, FP, FN)

### 3. Test Comparisons
- pfLDH/pvLDH RDT vs Microscopy (Gold Standard)
- pfLDH/pvLDH RDT vs qPCR (Reference)
- pfHRP2 RDT vs Microscopy
- pfHRP2 RDT vs qPCR
- Microscopy vs qPCR

### 4. Stratified Analysis
Performance metrics stratified by:
- Site (6 sentinel sites)
- Season (Major vs Minor transmission)
- Level (Community vs Health Center)
- Symptomatic status (Symptomatic vs Asymptomatic)
- Age group

### 5. Cross-Tabulation Tables
- Test agreement tables
- Gene deletion vs RDT performance
- HRP2/HRP3 deletion analysis
- Site by season distribution
- Clinical presentation analysis

### 6. Species-Specific Analysis
- P. falciparum vs P. vivax detection
- Mixed infection analysis
- Species agreement between diagnostic methods

## Installation

### Prerequisites

- Python 3.7 or higher
- pip package manager

### Required Packages

```bash
pip install pandas openpyxl numpy scipy
```

Or install all dependencies at once:

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
python malaria_rdt_analysis_toolkit.py <input_csv_file> [output_excel_file]
```

### Examples

**Example 1**: Using default output filename
```bash
python malaria_rdt_analysis_toolkit.py 5343_121125_v3_clnd.csv
```
This creates: `Malaria_RDT_Analysis_Results.xlsx`

**Example 2**: Custom output filename
```bash
python malaria_rdt_analysis_toolkit.py 5343_121125_v3_clnd.csv My_Results.xlsx
```
This creates: `My_Results.xlsx`

**Example 3**: Full path
```bash
python malaria_rdt_analysis_toolkit.py /path/to/data.csv /path/to/results.xlsx
```

## Input Data Format

The toolkit expects a CSV file with the following key columns:

### Required Columns:
- `id`: Patient identifier
- `hc`: Health center/site name
- `season`: Transmission season (Major/Minor)
- `level`: Testing level (Health Center/Community)
- `asymp_symptomatic`: Patient type (Symptomatic/Asymptomatic)
- `sex`: Patient sex (Male/Female)
- `age`: Patient age in years
- `age_group`: Age group category

### Diagnostic Test Columns:
- `pfhrp2_species`: pfHRP2 RDT result
- `pldh_species`: pfLDH/pvLDH RDT result
- `mic_species`: Microscopy result
- `qpcr_species`: qPCR result

### Gene Deletion Columns (Optional):
- `hrp2_del`: HRP2 gene deletion status (0/1)
- `hrp3_del`: HRP3 gene deletion status (0/1)
- `double_del`: Double deletion status (0/1)
- `pfhrp2_gene_del_status`: Gene deletion description

### Clinical Data (Optional):
- `fever`: Fever status (Yes/No)
- `headache`, `lassitude`, `fatigue`, etc.
- `temp`: Temperature
- `mic_parasite_density`: Parasite density from microscopy
- `parasite_stage`: Life cycle stage

## Output

The toolkit generates a comprehensive Excel workbook with 8 sheets:

### Sheet 1: Summary
- Study overview
- Key statistics
- Overall sample characteristics

### Sheet 2: Descriptive_Statistics
- Demographics
- Site distribution
- Season distribution
- Level distribution
- Symptomatic vs Asymptomatic breakdown
- Age group distribution
- Test positivity rates
- Gene deletion summary

### Sheet 3: Diagnostic_Performance
- Main performance metrics table
- Sensitivity, Specificity, PPV, NPV, Accuracy
- All metrics include 95% Confidence Intervals
- Formatted as: `XX.X% (CI: XX.X-XX.X)`

### Sheet 4: Confusion_Matrices
- True Positives (TP)
- True Negatives (TN)
- False Positives (FP)
- False Negatives (FN)
- Total sample size for each comparison

### Sheet 5: Detailed_Performance
- All performance metrics with separate CI columns
- Individual confidence interval bounds
- Raw data for further analysis

### Sheet 6: Stratified_Analysis
- Performance by Site
- Performance by Season
- Performance by Level (Community vs Facility)
- Performance by Symptomatic Status
- Performance by Age Group

### Sheet 7: Cross_Tabulations
- pfLDH RDT vs Microscopy
- pfLDH RDT vs qPCR
- pfHRP2 RDT vs Microscopy
- HRP2 Deletion vs pfHRP2 RDT performance
- Double Deletion vs pfHRP2 RDT
- Site by Season distribution
- Fever vs Microscopy result

### Sheet 8: Species_Analysis
- Species distribution by each test method
- P. falciparum prevalence
- P. vivax prevalence
- Mixed infection rates
- Species agreement between methods

## Formatting Features

The Excel output includes:
- Professional color-coded headers (dark blue with white text)
- Auto-adjusted column widths
- Cell borders for readability
- Centered text alignment
- Bold titles and section headers
- Proper wrapping for long text

## Performance Metrics Calculation

### Sensitivity (True Positive Rate)
```
Sensitivity = TP / (TP + FN)
```
Measures the proportion of actual positives correctly identified.

### Specificity (True Negative Rate)
```
Specificity = TN / (TN + FP)
```
Measures the proportion of actual negatives correctly identified.

### Positive Predictive Value (PPV)
```
PPV = TP / (TP + FP)
```
Probability that a positive test result is truly positive.

### Negative Predictive Value (NPV)
```
NPV = TN / (TN + FN)
```
Probability that a negative test result is truly negative.

### Accuracy
```
Accuracy = (TP + TN) / (TP + TN + FP + FN)
```
Overall proportion of correct classifications.

### 95% Confidence Intervals
All metrics include Wilson score confidence intervals, which provide accurate coverage even for proportions near 0 or 1.

## Customization

### Modifying the Toolkit

The toolkit is organized into a Python class `MalariaRDTAnalysisTool` with modular methods:

```python
# Initialize
tool = MalariaRDTAnalysisTool('data.csv')

# Load data
tool.load_data()

# Generate specific analyses
tool.generate_descriptive_statistics()
tool.generate_diagnostic_performance_tables()
tool.generate_stratified_analysis()
tool.generate_cross_tabulations()
tool.generate_species_analysis()

# Export
tool.export_to_excel('output.xlsx')
```

### Adding Custom Analyses

You can extend the toolkit by adding new methods:

```python
def my_custom_analysis(self):
    # Your analysis code here
    custom_results = {}
    # ...
    self.results['my_custom'] = custom_results
    return custom_results
```

## Troubleshooting

### Common Issues

**1. Module not found error**
```
Solution: Install required packages
pip install pandas openpyxl numpy scipy
```

**2. File not found error**
```
Solution: Check that the CSV file path is correct
Use absolute paths if relative paths don't work
```

**3. Encoding errors**
```
Solution: The toolkit uses 'utf-8-sig' encoding
If issues persist, open CSV in Excel and save as CSV UTF-8
```

**4. Empty results**
```
Solution: Verify column names match expected format
Check that data contains required columns
```

**5. Memory errors with large datasets**
```
Solution: Process data in chunks or increase system memory
The toolkit is optimized for datasets up to 10,000 records
```

## Data Quality Checks

The toolkit automatically:
- Handles missing values
- Converts data types appropriately
- Filters out invalid entries
- Calculates metrics only when sufficient data exists
- Provides sample size information for all metrics

## Citation

If you use this toolkit in your research, please cite:

```
Malaria RDT Diagnostic Performance Analysis Toolkit
Version 1.0 (2024)
Evaluation of pfLDH/pvLDH-based RDT in response to pfhrp2 gene deletion in Ethiopia
Multicenter Study across 6 sentinel sites
```

## Study Objectives

### General Objective
To evaluate the diagnostic performance of PfLDH/pvLDH malaria rapid diagnostic kits against the golden-standard of light microscope and the reference method of qPCR at selected sentinel sites of Ethiopia.

### Specific Objectives
To assess the diagnostic performance like sensitivity and specificity of pfpldh/Pvpldh malaria RDTs compared to gold standard microscopy and quantitative polymerase chain reaction (PCR) methods.

## Support

For questions or issues with the toolkit:
1. Check this README for common solutions
2. Verify your input data format
3. Review the console output for specific error messages
4. Check that all required columns are present in your CSV

## Version History

- **v1.0** (December 2024): Initial release
  - Comprehensive diagnostic performance metrics
  - Stratified analysis capabilities
  - Professional Excel output with formatting
  - Support for gene deletion analysis
  - Species-specific analysis
  - Cross-tabulation tables

## License

This toolkit is provided for research and educational purposes.

## Acknowledgments

Developed for the multicenter evaluation study of pfLDH/pvLDH-based RDT performance in response to pfhrp2 gene deletion in Ethiopia across 6 sentinel sites (Mizan, Abol, Hamusit, Legehare, Abiadi, and Assossa).
