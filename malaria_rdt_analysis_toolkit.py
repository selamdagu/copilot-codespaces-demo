#!/usr/bin/env python3
"""
Malaria RDT Diagnostic Performance Analysis Toolkit
====================================================
Automated Excel data analysis toolkit for evaluating diagnostic performance
of pfLDH/pvLDH based RDT in response to pfhrp2 gene deletion in Ethiopia

Study: Multicenter evaluation across 6 sentinel sites
Author: Automated Analysis Toolkit
Date: December 2024
"""

import pandas as pd
import numpy as np
from scipy import stats
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
warnings.filterwarnings('ignore')


class MalariaRDTAnalysisTool:
    """Main class for malaria RDT diagnostic performance analysis"""

    def __init__(self, data_file):
        """Initialize with dataset file path"""
        self.data_file = data_file
        self.df = None
        self.results = {}

        # Site mapping
        self.site_map = {
            1: 'Mizan',
            2: 'Abol',
            3: 'Hamusit',
            4: 'Legehare',
            5: 'Abiadi',
            6: 'Assossa'
        }

        # Season mapping
        self.season_map = {
            1: 'Major Transmission',
            2: 'Minor Transmission'
        }

    def load_data(self):
        """Load and preprocess the dataset"""
        print("Loading dataset...")
        self.df = pd.read_csv(self.data_file, encoding='utf-8-sig')
        print(f"Dataset loaded: {len(self.df)} records")
        print(f"Columns: {len(self.df.columns)}")

        # Clean column names
        self.df.columns = self.df.columns.str.strip()

        # Convert numeric columns to proper types
        if 'age' in self.df.columns:
            self.df['age'] = pd.to_numeric(self.df['age'], errors='coerce')

        if 'mic_parasite_density' in self.df.columns:
            self.df['mic_parasite_density'] = pd.to_numeric(self.df['mic_parasite_density'], errors='coerce')

        return self.df

    def standardize_results(self, series, test_name):
        """Standardize test results to binary positive/negative"""
        if series is None or series.empty:
            return pd.Series([np.nan] * len(self.df))

        # Create binary results
        positive_values = ['P. falciparum Positive', 'P. vivax Positive',
                          'Mixed Infection', 'Positive']
        negative_values = ['Negative', 'negative']

        binary = series.apply(lambda x:
            1 if pd.notna(x) and any(pos in str(x) for pos in positive_values)
            else (0 if pd.notna(x) and any(neg in str(x) for neg in negative_values)
                  else np.nan))

        return binary

    def calculate_diagnostic_metrics(self, test_result, reference_result, test_name, ref_name):
        """Calculate sensitivity, specificity, PPV, NPV, accuracy with 95% CI"""
        # Remove missing values
        valid_mask = test_result.notna() & reference_result.notna()
        test = test_result[valid_mask]
        ref = reference_result[valid_mask]

        if len(test) == 0:
            return None

        # Create contingency table
        tp = ((test == 1) & (ref == 1)).sum()  # True Positive
        tn = ((test == 0) & (ref == 0)).sum()  # True Negative
        fp = ((test == 1) & (ref == 0)).sum()  # False Positive
        fn = ((test == 0) & (ref == 1)).sum()  # False Negative

        total = tp + tn + fp + fn

        # Calculate metrics
        sensitivity = tp / (tp + fn) if (tp + fn) > 0 else np.nan
        specificity = tn / (tn + fp) if (tn + fp) > 0 else np.nan
        ppv = tp / (tp + fp) if (tp + fp) > 0 else np.nan
        npv = tn / (tn + fn) if (tn + fn) > 0 else np.nan
        accuracy = (tp + tn) / total if total > 0 else np.nan

        # Calculate 95% Confidence Intervals (Wilson score interval)
        def wilson_ci(x, n, z=1.96):
            """Wilson score confidence interval"""
            if n == 0 or pd.isna(x):
                return (np.nan, np.nan)
            p = x / n
            denominator = 1 + z**2/n
            centre = (p + z**2/(2*n)) / denominator
            margin = z * np.sqrt(p*(1-p)/n + z**2/(4*n**2)) / denominator
            return (max(0, centre - margin), min(1, centre + margin))

        sens_ci = wilson_ci(tp, tp + fn)
        spec_ci = wilson_ci(tn, tn + fp)
        ppv_ci = wilson_ci(tp, tp + fp)
        npv_ci = wilson_ci(tn, tn + fn)
        acc_ci = wilson_ci(tp + tn, total)

        results = {
            'Test': test_name,
            'Reference': ref_name,
            'TP': int(tp),
            'TN': int(tn),
            'FP': int(fp),
            'FN': int(fn),
            'Total': int(total),
            'Sensitivity': sensitivity,
            'Sensitivity_CI_Lower': sens_ci[0],
            'Sensitivity_CI_Upper': sens_ci[1],
            'Specificity': specificity,
            'Specificity_CI_Lower': spec_ci[0],
            'Specificity_CI_Upper': spec_ci[1],
            'PPV': ppv,
            'PPV_CI_Lower': ppv_ci[0],
            'PPV_CI_Upper': ppv_ci[1],
            'NPV': npv,
            'NPV_CI_Lower': npv_ci[0],
            'NPV_CI_Upper': npv_ci[1],
            'Accuracy': accuracy,
            'Accuracy_CI_Lower': acc_ci[0],
            'Accuracy_CI_Upper': acc_ci[1]
        }

        return results

    def generate_descriptive_statistics(self):
        """Generate descriptive statistics tables"""
        print("\nGenerating descriptive statistics...")

        results = {}

        # 1. Overall sample characteristics
        overall_stats = pd.DataFrame({
            'Characteristic': ['Total Patients', 'Mean Age (years)', 'Age Range',
                              'Male', 'Female'],
            'N (%)': [
                f"{len(self.df)}",
                f"{self.df['age'].mean():.1f} ± {self.df['age'].std():.1f}",
                f"{self.df['age'].min()}-{self.df['age'].max()}",
                f"{(self.df['sex'] == 'Male').sum()} ({(self.df['sex'] == 'Male').sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['sex'] == 'Female').sum()} ({(self.df['sex'] == 'Female').sum()/len(self.df)*100:.1f}%)"
            ]
        })
        results['1_Overall_Sample_Characteristics'] = overall_stats

        # 2. Distribution by site
        site_dist = self.df['hc'].value_counts().reset_index()
        site_dist.columns = ['Site', 'N']
        site_dist['Percentage'] = (site_dist['N'] / site_dist['N'].sum() * 100).round(1)
        site_dist = site_dist.sort_values('Site')
        results['2_Distribution_by_Site'] = site_dist

        # 3. Distribution by season
        season_dist = self.df['season'].value_counts().reset_index()
        season_dist.columns = ['Season', 'N']
        season_dist['Percentage'] = (season_dist['N'] / season_dist['N'].sum() * 100).round(1)
        results['3_Distribution_by_Season'] = season_dist

        # 4. Distribution by level
        level_dist = self.df['level'].value_counts().reset_index()
        level_dist.columns = ['Level', 'N']
        level_dist['Percentage'] = (level_dist['N'] / level_dist['N'].sum() * 100).round(1)
        results['4_Distribution_by_Level'] = level_dist

        # 5. Symptomatic vs Asymptomatic
        symp_dist = self.df['asymp_symptomatic'].value_counts().reset_index()
        symp_dist.columns = ['Patient Type', 'N']
        symp_dist['Percentage'] = (symp_dist['N'] / symp_dist['N'].sum() * 100).round(1)
        results['5_Symptomatic_vs_Asymptomatic'] = symp_dist

        # 6. Age group distribution
        age_group_dist = self.df['age_group'].value_counts().reset_index()
        age_group_dist.columns = ['Age Group', 'N']
        age_group_dist['Percentage'] = (age_group_dist['N'] / age_group_dist['N'].sum() * 100).round(1)

        # Sort age groups
        age_order = ['<1', '1-2', '3–5', '6–9', '10–19', '20–29', '30–39', '40–49', '50–59', '≥60']
        age_group_dist['sort_order'] = age_group_dist['Age Group'].apply(
            lambda x: age_order.index(x) if x in age_order else 999
        )
        age_group_dist = age_group_dist.sort_values('sort_order').drop('sort_order', axis=1)
        results['6_Age_Group_Distribution'] = age_group_dist

        # 7. Test positivity rates
        positivity = []

        # Count positive results for each test
        for test_col, test_name in [
            ('pfhrp2_species', 'pfHRP2 RDT'),
            ('pldh_species', 'pfLDH/pvLDH RDT'),
            ('mic_species', 'Microscopy'),
            ('qpcr_species', 'qPCR')
        ]:
            if test_col in self.df.columns:
                total = self.df[test_col].notna().sum()
                pos_count = self.df[test_col].apply(
                    lambda x: any(p in str(x) for p in ['Positive', 'Infection']) if pd.notna(x) else False
                ).sum()
                pos_pct = (pos_count / total * 100) if total > 0 else 0

                positivity.append({
                    'Test Method': test_name,
                    'Total Tested': total,
                    'Positive': pos_count,
                    'Positivity Rate (%)': round(pos_pct, 2)
                })

        results['7_Test_Positivity_Rates'] = pd.DataFrame(positivity)

        # 8. Gene deletion status
        if 'pfhrp2_gene_del_status' in self.df.columns:
            gene_del = self.df['pfhrp2_gene_del_status'].value_counts().reset_index()
            gene_del.columns = ['Gene Deletion Status', 'N']
            gene_del['Percentage'] = (gene_del['N'] / gene_del['N'].sum() * 100).round(1)
            results['8_Gene_Deletion_Status'] = gene_del

        # 9. HRP2/HRP3 deletion summary
        deletion_summary = []
        for col, name in [('hrp2_del', 'HRP2 Deletion'),
                         ('hrp3_del', 'HRP3 Deletion'),
                         ('double_del', 'Double Deletion (HRP2+HRP3)')]:
            if col in self.df.columns:
                valid_data = self.df[col].notna()
                total = valid_data.sum()
                deleted = (self.df[col] == 1).sum()
                pct = (deleted / total * 100) if total > 0 else 0

                deletion_summary.append({
                    'Deletion Type': name,
                    'Total Tested': int(total),
                    'Deleted': int(deleted),
                    'Percentage (%)': round(pct, 2)
                })

        if deletion_summary:
            results['9_Gene_Deletion_Summary'] = pd.DataFrame(deletion_summary)

        self.results['descriptive_stats'] = results
        return results

    def generate_diagnostic_performance_tables(self):
        """Generate diagnostic performance comparison tables"""
        print("\nGenerating diagnostic performance tables...")

        # Standardize test results to binary
        pfhrp2_binary = self.standardize_results(self.df['pfhrp2_species'], 'pfhrp2')
        pldh_binary = self.standardize_results(self.df['pldh_species'], 'pldh')
        mic_binary = self.standardize_results(self.df['mic_species'], 'microscopy')
        qpcr_binary = self.standardize_results(self.df['qpcr_species'], 'qpcr')

        performance_results = []

        # 1. pfLDH/pvLDH RDT vs Microscopy (Gold Standard)
        print("  - pfLDH/pvLDH RDT vs Microscopy...")
        result = self.calculate_diagnostic_metrics(
            pldh_binary, mic_binary,
            'pfLDH/pvLDH RDT', 'Microscopy (Gold Standard)'
        )
        if result:
            performance_results.append(result)

        # 2. pfLDH/pvLDH RDT vs qPCR (Reference)
        print("  - pfLDH/pvLDH RDT vs qPCR...")
        result = self.calculate_diagnostic_metrics(
            pldh_binary, qpcr_binary,
            'pfLDH/pvLDH RDT', 'qPCR (Reference)'
        )
        if result:
            performance_results.append(result)

        # 3. pfHRP2 RDT vs Microscopy
        print("  - pfHRP2 RDT vs Microscopy...")
        result = self.calculate_diagnostic_metrics(
            pfhrp2_binary, mic_binary,
            'pfHRP2 RDT', 'Microscopy (Gold Standard)'
        )
        if result:
            performance_results.append(result)

        # 4. pfHRP2 RDT vs qPCR
        print("  - pfHRP2 RDT vs qPCR...")
        result = self.calculate_diagnostic_metrics(
            pfhrp2_binary, qpcr_binary,
            'pfHRP2 RDT', 'qPCR (Reference)'
        )
        if result:
            performance_results.append(result)

        # 5. Microscopy vs qPCR
        print("  - Microscopy vs qPCR...")
        result = self.calculate_diagnostic_metrics(
            mic_binary, qpcr_binary,
            'Microscopy', 'qPCR (Reference)'
        )
        if result:
            performance_results.append(result)

        # Create summary table
        if performance_results:
            perf_df = pd.DataFrame(performance_results)

            # Format the main performance metrics table
            summary_cols = ['Test', 'Reference', 'Total', 'Sensitivity', 'Specificity',
                          'PPV', 'NPV', 'Accuracy']
            summary_table = perf_df[summary_cols].copy()

            # Format percentages with CI
            for metric in ['Sensitivity', 'Specificity', 'PPV', 'NPV', 'Accuracy']:
                summary_table[metric] = perf_df.apply(
                    lambda row: f"{row[metric]*100:.1f}% ({row[f'{metric}_CI_Lower']*100:.1f}-{row[f'{metric}_CI_Upper']*100:.1f})"
                    if not pd.isna(row[metric]) else 'N/A',
                    axis=1
                )

            # Confusion matrix table
            confusion_cols = ['Test', 'Reference', 'TP', 'TN', 'FP', 'FN', 'Total']
            confusion_table = perf_df[confusion_cols].copy()

            self.results['performance_summary'] = summary_table
            self.results['confusion_matrix'] = confusion_table
            self.results['performance_detailed'] = perf_df

        return self.results

    def generate_stratified_analysis(self):
        """Generate stratified analysis by site, season, level, and symptoms"""
        print("\nGenerating stratified analysis...")

        stratified_results = {}

        # Standardize test results
        pldh_binary = self.standardize_results(self.df['pldh_species'], 'pldh')
        mic_binary = self.standardize_results(self.df['mic_species'], 'microscopy')
        qpcr_binary = self.standardize_results(self.df['qpcr_species'], 'qpcr')

        # 1. Performance by Site
        print("  - By site...")
        by_site = []
        for site in self.df['hc'].dropna().unique():
            site_mask = self.df['hc'] == site
            result = self.calculate_diagnostic_metrics(
                pldh_binary[site_mask], mic_binary[site_mask],
                f'Site: {site}', 'Microscopy'
            )
            if result:
                result['Stratification'] = 'Site'
                result['Stratum'] = site
                by_site.append(result)

        if by_site:
            stratified_results['By_Site'] = pd.DataFrame(by_site)

        # 2. Performance by Season
        print("  - By season...")
        by_season = []
        for season in self.df['season'].dropna().unique():
            season_mask = self.df['season'] == season
            result = self.calculate_diagnostic_metrics(
                pldh_binary[season_mask], mic_binary[season_mask],
                f'Season: {season}', 'Microscopy'
            )
            if result:
                result['Stratification'] = 'Season'
                result['Stratum'] = season
                by_season.append(result)

        if by_season:
            stratified_results['By_Season'] = pd.DataFrame(by_season)

        # 3. Performance by Level
        print("  - By level...")
        by_level = []
        for level in self.df['level'].dropna().unique():
            level_mask = self.df['level'] == level
            result = self.calculate_diagnostic_metrics(
                pldh_binary[level_mask], mic_binary[level_mask],
                f'Level: {level}', 'Microscopy'
            )
            if result:
                result['Stratification'] = 'Level'
                result['Stratum'] = level
                by_level.append(result)

        if by_level:
            stratified_results['By_Level'] = pd.DataFrame(by_level)

        # 4. Performance by Symptomatic Status
        print("  - By symptomatic status...")
        by_symptoms = []
        for symp in self.df['asymp_symptomatic'].dropna().unique():
            symp_mask = self.df['asymp_symptomatic'] == symp
            result = self.calculate_diagnostic_metrics(
                pldh_binary[symp_mask], mic_binary[symp_mask],
                f'{symp}', 'Microscopy'
            )
            if result:
                result['Stratification'] = 'Symptoms'
                result['Stratum'] = symp
                by_symptoms.append(result)

        if by_symptoms:
            stratified_results['By_Symptoms'] = pd.DataFrame(by_symptoms)

        # 5. Performance by Age Group
        print("  - By age group...")
        by_age = []
        for age_grp in self.df['age_group'].dropna().unique():
            age_mask = self.df['age_group'] == age_grp
            n_cases = age_mask.sum()
            if n_cases >= 10:  # Only include age groups with sufficient data
                result = self.calculate_diagnostic_metrics(
                    pldh_binary[age_mask], mic_binary[age_mask],
                    f'Age: {age_grp}', 'Microscopy'
                )
                if result:
                    result['Stratification'] = 'Age Group'
                    result['Stratum'] = age_grp
                    by_age.append(result)

        if by_age:
            stratified_results['By_Age_Group'] = pd.DataFrame(by_age)

        self.results['stratified_analysis'] = stratified_results
        return stratified_results

    def generate_cross_tabulations(self):
        """Generate cross-tabulation tables"""
        print("\nGenerating cross-tabulation tables...")

        crosstab_results = {}

        # 1. Test agreement table (all 4 tests)
        print("  - Test agreement tables...")

        # Create simplified test results (Positive/Negative)
        test_results = pd.DataFrame({
            'pfHRP2_RDT': self.df['pfhrp2_species'].apply(
                lambda x: 'Positive' if pd.notna(x) and 'Positive' in str(x) or 'Infection' in str(x)
                else ('Negative' if pd.notna(x) and 'Negative' in str(x) else 'Missing')
            ),
            'pfLDH_RDT': self.df['pldh_species'].apply(
                lambda x: 'Positive' if pd.notna(x) and 'Positive' in str(x) or 'Infection' in str(x)
                else ('Negative' if pd.notna(x) and 'Negative' in str(x) else 'Missing')
            ),
            'Microscopy': self.df['mic_species'].apply(
                lambda x: 'Positive' if pd.notna(x) and 'Positive' in str(x) or 'Infection' in str(x)
                else ('Negative' if pd.notna(x) and 'Negative' in str(x) else 'Missing')
            ),
            'qPCR': self.df['qpcr_species'].apply(
                lambda x: 'Positive' if pd.notna(x) and 'Positive' in str(x) or 'Infection' in str(x)
                else ('Negative' if pd.notna(x) and 'Negative' in str(x) else 'Missing')
            )
        })

        # pfLDH RDT vs Microscopy
        ct1 = pd.crosstab(
            test_results['pfLDH_RDT'],
            test_results['Microscopy'],
            margins=True, margins_name='Total'
        )
        crosstab_results['pfLDH_RDT_vs_Microscopy'] = ct1

        # pfLDH RDT vs qPCR
        ct2 = pd.crosstab(
            test_results['pfLDH_RDT'],
            test_results['qPCR'],
            margins=True, margins_name='Total'
        )
        crosstab_results['pfLDH_RDT_vs_qPCR'] = ct2

        # pfHRP2 RDT vs Microscopy
        ct3 = pd.crosstab(
            test_results['pfHRP2_RDT'],
            test_results['Microscopy'],
            margins=True, margins_name='Total'
        )
        crosstab_results['pfHRP2_RDT_vs_Microscopy'] = ct3

        # 2. Gene deletion vs RDT performance
        if 'hrp2_del' in self.df.columns:
            print("  - Gene deletion analysis...")

            # HRP2 deletion vs pfHRP2 RDT performance
            gene_del_perf = pd.crosstab(
                self.df['hrp2_del'].apply(lambda x: 'Deleted' if x == 1 else 'Not Deleted' if x == 0 else 'Unknown'),
                test_results['pfHRP2_RDT'],
                margins=True, margins_name='Total'
            )
            crosstab_results['HRP2_Deletion_vs_pfHRP2_RDT'] = gene_del_perf

            # Double deletion analysis
            if 'double_del' in self.df.columns:
                double_del_perf = pd.crosstab(
                    self.df['double_del'].apply(lambda x: 'Double Deleted' if x == 1 else 'Not Double Deleted' if x == 0 else 'Unknown'),
                    test_results['pfHRP2_RDT'],
                    margins=True, margins_name='Total'
                )
                crosstab_results['Double_Deletion_vs_pfHRP2_RDT'] = double_del_perf

        # 3. Site by Season
        print("  - Site by season...")
        site_season = pd.crosstab(
            self.df['hc'],
            self.df['season'],
            margins=True, margins_name='Total'
        )
        crosstab_results['Site_by_Season'] = site_season

        # 4. Clinical presentation
        print("  - Clinical presentation...")
        if 'fever' in self.df.columns:
            fever_test = pd.crosstab(
                self.df['fever'].apply(lambda x: 'Yes' if x == 'Yes' else ('No' if x == 'No' else 'Unknown')),
                test_results['Microscopy'],
                margins=True, margins_name='Total'
            )
            crosstab_results['Fever_vs_Microscopy_Result'] = fever_test

        self.results['crosstabs'] = crosstab_results
        return crosstab_results

    def generate_species_analysis(self):
        """Analyze P. falciparum vs P. vivax vs Mixed infections"""
        print("\nGenerating species-specific analysis...")

        species_results = {}

        # Extract species information from each test
        def categorize_species(result):
            if pd.isna(result):
                return 'Not Tested'
            result_str = str(result)
            if 'falciparum' in result_str and 'vivax' in result_str:
                return 'Mixed'
            elif 'Mixed' in result_str:
                return 'Mixed'
            elif 'falciparum' in result_str:
                return 'P. falciparum'
            elif 'vivax' in result_str:
                return 'P. vivax'
            elif 'Negative' in result_str:
                return 'Negative'
            else:
                return 'Other'

        # Species distribution by each diagnostic method
        for col, name in [
            ('pfhrp2_species', 'pfHRP2_RDT'),
            ('pldh_species', 'pfLDH_RDT'),
            ('mic_species', 'Microscopy'),
            ('qpcr_species', 'qPCR')
        ]:
            if col in self.df.columns:
                species_cat = self.df[col].apply(categorize_species)
                species_count = species_cat.value_counts().reset_index()
                species_count.columns = ['Species', 'Count']
                species_count['Percentage'] = (species_count['Count'] / species_count['Count'].sum() * 100).round(2)
                species_results[f'{name}_Species_Distribution'] = species_count

        # Species agreement between tests
        species_comparison = pd.DataFrame({
            'Microscopy': self.df['mic_species'].apply(categorize_species),
            'qPCR': self.df['qpcr_species'].apply(categorize_species),
            'pfLDH_RDT': self.df['pldh_species'].apply(categorize_species)
        })

        # Microscopy vs qPCR species agreement
        mic_qpcr_agreement = pd.crosstab(
            species_comparison['Microscopy'],
            species_comparison['qPCR'],
            margins=True, margins_name='Total'
        )
        species_results['Microscopy_vs_qPCR_Species'] = mic_qpcr_agreement

        # pfLDH RDT vs Microscopy species agreement
        rdt_mic_agreement = pd.crosstab(
            species_comparison['pfLDH_RDT'],
            species_comparison['Microscopy'],
            margins=True, margins_name='Total'
        )
        species_results['pfLDH_RDT_vs_Microscopy_Species'] = rdt_mic_agreement

        self.results['species_analysis'] = species_results
        return species_results

    def generate_summary_statistics(self):
        """Generate overall summary statistics"""
        print("\nGenerating summary statistics...")

        summary = {}

        # Study overview
        overview = {
            'Metric': [
                'Total Patients Enrolled',
                'Number of Sites',
                'Study Period (Seasons)',
                'Age Range (years)',
                'Mean Age ± SD (years)',
                'Male Patients (%)',
                'Female Patients (%)',
                'Symptomatic Patients (%)',
                'Asymptomatic Patients (%)',
                'Health Center Level (%)',
                'Community Level (%)'
            ],
            'Value': [
                len(self.df),
                self.df['hc'].nunique(),
                'Major & Minor Transmission',
                f"{self.df['age'].min()}-{self.df['age'].max()}",
                f"{self.df['age'].mean():.1f} ± {self.df['age'].std():.1f}",
                f"{(self.df['sex'] == 'Male').sum()} ({(self.df['sex'] == 'Male').sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['sex'] == 'Female').sum()} ({(self.df['sex'] == 'Female').sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['asymp_symptomatic'] == 'Symptomatic').sum()} ({(self.df['asymp_symptomatic'] == 'Symptomatic').sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['asymp_symptomatic'].str.contains('Asmp', na=False)).sum()} ({(self.df['asymp_symptomatic'].str.contains('Asmp', na=False)).sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['level'] == 'Health Center').sum()} ({(self.df['level'] == 'Health Center').sum()/len(self.df)*100:.1f}%)",
                f"{(self.df['level'] == 'Community').sum()} ({(self.df['level'] == 'Community').sum()/len(self.df)*100:.1f}%)"
            ]
        }
        summary['Study_Overview'] = pd.DataFrame(overview)

        self.results['summary'] = summary
        return summary

    def export_to_excel(self, output_file='Malaria_RDT_Analysis_Results.xlsx'):
        """Export all results to a formatted Excel file"""
        print(f"\nExporting results to {output_file}...")

        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:

            # 1. Summary Sheet
            if 'summary' in self.results:
                for sheet_name, df in self.results['summary'].items():
                    df.to_excel(writer, sheet_name='Summary', index=False)

            # 2. Descriptive Statistics
            if 'descriptive_stats' in self.results:
                row_offset = 0
                for table_name, df in self.results['descriptive_stats'].items():
                    df.to_excel(writer, sheet_name='Descriptive_Statistics',
                              startrow=row_offset, index=False)
                    row_offset += len(df) + 3

            # 3. Diagnostic Performance
            if 'performance_summary' in self.results:
                self.results['performance_summary'].to_excel(
                    writer, sheet_name='Diagnostic_Performance', index=False
                )

            # 4. Confusion Matrices
            if 'confusion_matrix' in self.results:
                self.results['confusion_matrix'].to_excel(
                    writer, sheet_name='Confusion_Matrices', index=False
                )

            # 5. Detailed Performance
            if 'performance_detailed' in self.results:
                self.results['performance_detailed'].to_excel(
                    writer, sheet_name='Detailed_Performance', index=False
                )

            # 6. Stratified Analysis
            if 'stratified_analysis' in self.results:
                row_offset = 0
                for strata_name, df in self.results['stratified_analysis'].items():
                    if isinstance(df, pd.DataFrame):
                        # Select key columns for stratified display
                        display_cols = ['Stratum', 'Total', 'Sensitivity', 'Specificity',
                                      'PPV', 'NPV', 'Accuracy']
                        display_cols = [col for col in display_cols if col in df.columns]

                        df_display = df[display_cols].copy()

                        # Format metrics as percentages
                        for col in ['Sensitivity', 'Specificity', 'PPV', 'NPV', 'Accuracy']:
                            if col in df_display.columns:
                                df_display[col] = df[col].apply(
                                    lambda x: f"{x*100:.1f}%" if not pd.isna(x) else 'N/A'
                                )

                        df_display.to_excel(writer, sheet_name='Stratified_Analysis',
                                          startrow=row_offset, index=False)
                        # Add title
                        ws = writer.sheets['Stratified_Analysis']
                        ws.cell(row=row_offset+1, column=1).value = strata_name.replace('_', ' ')
                        ws.cell(row=row_offset+1, column=1).font = Font(bold=True, size=12)

                        row_offset += len(df_display) + 4

            # 7. Cross-tabulations
            if 'crosstabs' in self.results:
                row_offset = 0
                for table_name, df in self.results['crosstabs'].items():
                    # Add table title
                    title_df = pd.DataFrame([[table_name.replace('_', ' ')]])
                    title_df.to_excel(writer, sheet_name='Cross_Tabulations',
                                    startrow=row_offset, index=False, header=False)

                    # Add the crosstab
                    df.to_excel(writer, sheet_name='Cross_Tabulations',
                              startrow=row_offset+1, index=True)
                    row_offset += len(df) + 5

            # 8. Species Analysis
            if 'species_analysis' in self.results:
                row_offset = 0
                for table_name, df in self.results['species_analysis'].items():
                    # Add table title
                    title_df = pd.DataFrame([[table_name.replace('_', ' ')]])
                    title_df.to_excel(writer, sheet_name='Species_Analysis',
                                    startrow=row_offset, index=False, header=False)

                    # Add the data
                    if isinstance(df, pd.DataFrame):
                        df.to_excel(writer, sheet_name='Species_Analysis',
                                  startrow=row_offset+1, index='Total' not in df.columns)
                    row_offset += len(df) + 4

        # Apply formatting
        self.format_excel_workbook(output_file)

        print(f"✓ Results exported successfully to {output_file}")
        return output_file

    def format_excel_workbook(self, filename):
        """Apply formatting to the Excel workbook"""
        print("  Applying formatting...")

        wb = load_workbook(filename)

        # Define styles
        header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
        header_font = Font(bold=True, color='FFFFFF', size=11)
        title_font = Font(bold=True, size=14, color='1F4E78')
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            # Format headers (first row)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border

            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width

            # Apply borders to all cells with data
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cell.border = border
                        cell.alignment = Alignment(vertical='center')

        wb.save(filename)

    def run_complete_analysis(self, output_file='Malaria_RDT_Analysis_Results.xlsx'):
        """Run complete analysis pipeline"""
        print("="*70)
        print("MALARIA RDT DIAGNOSTIC PERFORMANCE ANALYSIS TOOLKIT")
        print("="*70)
        print(f"Study: Multicenter evaluation of pfLDH/pvLDH based RDT")
        print(f"Response to pfhrp2 gene deletion in Ethiopia")
        print("="*70)

        # Load data
        self.load_data()

        # Generate all analyses
        self.generate_summary_statistics()
        self.generate_descriptive_statistics()
        self.generate_diagnostic_performance_tables()
        self.generate_stratified_analysis()
        self.generate_cross_tabulations()
        self.generate_species_analysis()

        # Export to Excel
        output_file = self.export_to_excel(output_file)

        print("\n" + "="*70)
        print("ANALYSIS COMPLETE!")
        print("="*70)
        print(f"\nResults saved to: {output_file}")
        print("\nGenerated sheets:")
        print("  1. Summary - Study overview and key statistics")
        print("  2. Descriptive_Statistics - Sample characteristics")
        print("  3. Diagnostic_Performance - Sensitivity, specificity, PPV, NPV")
        print("  4. Confusion_Matrices - TP, TN, FP, FN counts")
        print("  5. Detailed_Performance - Full metrics with confidence intervals")
        print("  6. Stratified_Analysis - Performance by site, season, level, symptoms")
        print("  7. Cross_Tabulations - Test agreement tables")
        print("  8. Species_Analysis - P. falciparum vs P. vivax analysis")
        print("="*70)

        return output_file


def main():
    """Main execution function"""
    import sys

    # Check if data file is provided
    if len(sys.argv) < 2:
        print("Usage: python malaria_rdt_analysis_toolkit.py <data_file.csv> [output_file.xlsx]")
        print("\nExample:")
        print("  python malaria_rdt_analysis_toolkit.py data.csv results.xlsx")
        sys.exit(1)

    data_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else 'Malaria_RDT_Analysis_Results.xlsx'

    # Create analysis tool and run
    tool = MalariaRDTAnalysisTool(data_file)
    tool.run_complete_analysis(output_file)


if __name__ == "__main__":
    main()
