"""
Automated Excel Data Analysis Toolkit for Malaria Diagnostic Performance Study
================================================================================
This toolkit generates comprehensive tables and figures for the evaluation of 
pfLDH/pvLDH based RDT diagnostic performance in Ethiopia.

Study: Multicenter evaluation across 6 sentinel sites
Total Cases: 5343 patient records
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, PieChart, Reference
import warnings
warnings.filterwarnings('ignore')

class MalariaAnalysisToolkit:
    """Main class for malaria diagnostic data analysis"""
    
    def __init__(self, csv_file_path):
        """Initialize with CSV file path"""
        self.csv_file = csv_file_path
        self.df = None
        self.wb = Workbook()
        self.wb.remove(self.wb.active)  # Remove default sheet
        
        # Site mapping
        self.site_mapping = {
            'Mizan HC': 1,
            'Abol HC': 2,
            'Hamusit HC': 3,
            'Legehare HC': 4,
            'Abi Adi Hospital': 5,
            'Asossa HC': 6
        }
        
    def load_data(self):
        """Load and preprocess the CSV data"""
        print("Loading data...")
        self.df = pd.read_csv(self.csv_file, encoding='utf-8-sig')
        
        # Clean column names
        self.df.columns = self.df.columns.str.strip()
        
        # Convert numeric columns
        numeric_cols = ['age', 'mic_parasite_density']
        for col in numeric_cols:
            if col in self.df.columns:
                self.df[col] = pd.to_numeric(self.df[col], errors='coerce')
        
        print(f"Data loaded: {len(self.df)} records")
        return self
    
    def calculate_diagnostic_performance(self, test_col, reference_col, species_filter=None):
        """
        Calculate sensitivity, specificity, PPV, NPV, and accuracy
        
        Parameters:
        - test_col: Column name for the test being evaluated
        - reference_col: Column name for the reference standard
        - species_filter: Optional filter for specific species
        """
        df_filtered = self.df.copy()
        
        # Filter for specific species if provided
        if species_filter:
            df_filtered = df_filtered[
                (df_filtered[reference_col].str.contains(species_filter, na=False)) |
                (df_filtered[test_col].str.contains(species_filter, na=False)) |
                (df_filtered[reference_col] == 'Negative') |
                (df_filtered[test_col] == 'Negative')
            ]
        
        # Create binary classifications
        test_positive = df_filtered[test_col].str.contains('Positive', na=False)
        ref_positive = df_filtered[reference_col].str.contains('Positive', na=False)
        
        # Calculate confusion matrix
        tp = ((test_positive) & (ref_positive)).sum()
        tn = ((~test_positive) & (~ref_positive)).sum()
        fp = ((test_positive) & (~ref_positive)).sum()
        fn = ((~test_positive) & (ref_positive)).sum()
        
        # Calculate metrics
        sensitivity = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
        specificity = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
        ppv = (tp / (tp + fp) * 100) if (tp + fp) > 0 else 0
        npv = (tn / (tn + fn) * 100) if (tn + fn) > 0 else 0
        accuracy = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
        
        return {
            'TP': tp, 'TN': tn, 'FP': fp, 'FN': fn,
            'Sensitivity': round(sensitivity, 2),
            'Specificity': round(specificity, 2),
            'PPV': round(ppv, 2),
            'NPV': round(npv, 2),
            'Accuracy': round(accuracy, 2),
            'Total': tp + tn + fp + fn
        }
    
    def create_summary_table(self):
        """Table 1: Overall Study Summary"""
        ws = self.wb.create_sheet("1_Study_Summary")
        
        # Title
        ws['A1'] = "Table 1: Overall Study Summary"
        ws['A1'].font = Font(bold=True, size=14)
        
        # Headers
        headers = ['Category', 'Subcategory', 'N', 'Percentage']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        # Total cases
        total = len(self.df)
        ws.cell(row=row, column=1, value="Total Cases")
        ws.cell(row=row, column=2, value="All")
        ws.cell(row=row, column=3, value=total)
        ws.cell(row=row, column=4, value="100.00%")
        row += 1
        
        # By Site
        ws.cell(row=row, column=1, value="By Site")
        for site, count in self.df['hc'].value_counts().items():
            ws.cell(row=row, column=2, value=site)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # By Season
        ws.cell(row=row, column=1, value="By Season")
        for season, count in self.df['season'].value_counts().items():
            ws.cell(row=row, column=2, value=season)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # By Level
        ws.cell(row=row, column=1, value="By Level")
        for level, count in self.df['level'].value_counts().items():
            ws.cell(row=row, column=2, value=level)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # By Patient Type
        ws.cell(row=row, column=1, value="By Patient Type")
        for ptype, count in self.df['asymp_symptomatic'].value_counts().items():
            ws.cell(row=row, column=2, value=ptype)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # By Sex
        ws.cell(row=row, column=1, value="By Sex")
        for sex, count in self.df['sex'].value_counts().items():
            ws.cell(row=row, column=2, value=sex)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # By Age Group
        ws.cell(row=row, column=1, value="By Age Group")
        for age_grp, count in self.df['age_group'].value_counts().items():
            ws.cell(row=row, column=2, value=str(age_grp))
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # Auto-adjust column widths
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws.column_dimensions[column].width = adjusted_width
        
        print("✓ Summary table created")
    
    def create_diagnostic_performance_table(self):
        """Table 2: Diagnostic Performance Metrics"""
        ws = self.wb.create_sheet("2_Diagnostic_Performance")
        
        # Title
        ws['A1'] = "Table 2: Diagnostic Performance of RDTs vs Reference Standards"
        ws['A1'].font = Font(bold=True, size=14)
        
        # Headers
        headers = ['Test', 'Reference', 'Species', 'Sensitivity %', 'Specificity %', 
                   'PPV %', 'NPV %', 'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        # pfHRP2 vs Microscopy
        for species in ['P. falciparum', 'P. vivax', 'All']:
            perf = self.calculate_diagnostic_performance(
                'pfhrp2_species', 'mic_species', 
                None if species == 'All' else species
            )
            ws.cell(row=row, column=1, value="pfHRP2 RDT")
            ws.cell(row=row, column=2, value="Microscopy")
            ws.cell(row=row, column=3, value=species)
            ws.cell(row=row, column=4, value=perf['Sensitivity'])
            ws.cell(row=row, column=5, value=perf['Specificity'])
            ws.cell(row=row, column=6, value=perf['PPV'])
            ws.cell(row=row, column=7, value=perf['NPV'])
            ws.cell(row=row, column=8, value=perf['Accuracy'])
            ws.cell(row=row, column=9, value=perf['Total'])
            row += 1
        
        # pLDH vs Microscopy
        for species in ['P. falciparum', 'P. vivax', 'All']:
            perf = self.calculate_diagnostic_performance(
                'pldh_species', 'mic_species',
                None if species == 'All' else species
            )
            ws.cell(row=row, column=1, value="pLDH RDT")
            ws.cell(row=row, column=2, value="Microscopy")
            ws.cell(row=row, column=3, value=species)
            ws.cell(row=row, column=4, value=perf['Sensitivity'])
            ws.cell(row=row, column=5, value=perf['Specificity'])
            ws.cell(row=row, column=6, value=perf['PPV'])
            ws.cell(row=row, column=7, value=perf['NPV'])
            ws.cell(row=row, column=8, value=perf['Accuracy'])
            ws.cell(row=row, column=9, value=perf['Total'])
            row += 1
        
        # pfHRP2 vs qPCR
        for species in ['P. falciparum', 'P. vivax', 'All']:
            perf = self.calculate_diagnostic_performance(
                'pfhrp2_species', 'qpcr_species',
                None if species == 'All' else species
            )
            ws.cell(row=row, column=1, value="pfHRP2 RDT")
            ws.cell(row=row, column=2, value="qPCR")
            ws.cell(row=row, column=3, value=species)
            ws.cell(row=row, column=4, value=perf['Sensitivity'])
            ws.cell(row=row, column=5, value=perf['Specificity'])
            ws.cell(row=row, column=6, value=perf['PPV'])
            ws.cell(row=row, column=7, value=perf['NPV'])
            ws.cell(row=row, column=8, value=perf['Accuracy'])
            ws.cell(row=row, column=9, value=perf['Total'])
            row += 1
        
        # pLDH vs qPCR
        for species in ['P. falciparum', 'P. vivax', 'All']:
            perf = self.calculate_diagnostic_performance(
                'pldh_species', 'qpcr_species',
                None if species == 'All' else species
            )
            ws.cell(row=row, column=1, value="pLDH RDT")
            ws.cell(row=row, column=2, value="qPCR")
            ws.cell(row=row, column=3, value=species)
            ws.cell(row=row, column=4, value=perf['Sensitivity'])
            ws.cell(row=row, column=5, value=perf['Specificity'])
            ws.cell(row=row, column=6, value=perf['PPV'])
            ws.cell(row=row, column=7, value=perf['NPV'])
            ws.cell(row=row, column=8, value=perf['Accuracy'])
            ws.cell(row=row, column=9, value=perf['Total'])
            row += 1
        
        # Microscopy vs qPCR
        for species in ['P. falciparum', 'P. vivax', 'All']:
            perf = self.calculate_diagnostic_performance(
                'mic_species', 'qpcr_species',
                None if species == 'All' else species
            )
            ws.cell(row=row, column=1, value="Microscopy")
            ws.cell(row=row, column=2, value="qPCR")
            ws.cell(row=row, column=3, value=species)
            ws.cell(row=row, column=4, value=perf['Sensitivity'])
            ws.cell(row=row, column=5, value=perf['Specificity'])
            ws.cell(row=row, column=6, value=perf['PPV'])
            ws.cell(row=row, column=7, value=perf['NPV'])
            ws.cell(row=row, column=8, value=perf['Accuracy'])
            ws.cell(row=row, column=9, value=perf['Total'])
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Diagnostic performance table created")
    
    def create_site_comparison_table(self):
        """Table 3: Performance by Site"""
        ws = self.wb.create_sheet("3_Performance_by_Site")
        
        ws['A1'] = "Table 3: Diagnostic Performance by Site"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Site', 'Test', 'Sensitivity %', 'Specificity %', 'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        for site in self.df['hc'].unique():
            if pd.isna(site):
                continue
            
            site_df = self.df[self.df['hc'] == site]
            
            # pfHRP2 vs qPCR for this site
            test_pos = site_df['pfhrp2_species'].str.contains('Positive', na=False)
            ref_pos = site_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=site)
            ws.cell(row=row, column=2, value="pfHRP2 vs qPCR")
            ws.cell(row=row, column=3, value=round(sens, 2))
            ws.cell(row=row, column=4, value=round(spec, 2))
            ws.cell(row=row, column=5, value=round(acc, 2))
            ws.cell(row=row, column=6, value=len(site_df))
            row += 1
            
            # pLDH vs qPCR for this site
            test_pos = site_df['pldh_species'].str.contains('Positive', na=False)
            ref_pos = site_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=site)
            ws.cell(row=row, column=2, value="pLDH vs qPCR")
            ws.cell(row=row, column=3, value=round(sens, 2))
            ws.cell(row=row, column=4, value=round(spec, 2))
            ws.cell(row=row, column=5, value=round(acc, 2))
            ws.cell(row=row, column=6, value=len(site_df))
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Site comparison table created")
    
    def create_season_comparison_table(self):
        """Table 4: Performance by Season"""
        ws = self.wb.create_sheet("4_Performance_by_Season")
        
        ws['A1'] = "Table 4: Diagnostic Performance by Transmission Season"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Season', 'Test', 'Reference', 'Sensitivity %', 'Specificity %', 
                   'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        for season in ['Major Transmission', 'Minor Transmission']:
            season_df = self.df[self.df['season'] == season]
            
            # pfHRP2 vs qPCR
            test_pos = season_df['pfhrp2_species'].str.contains('Positive', na=False)
            ref_pos = season_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=season)
            ws.cell(row=row, column=2, value="pfHRP2 RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(season_df))
            row += 1
            
            # pLDH vs qPCR
            test_pos = season_df['pldh_species'].str.contains('Positive', na=False)
            ref_pos = season_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=season)
            ws.cell(row=row, column=2, value="pLDH RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(season_df))
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Season comparison table created")
    
    def create_patient_type_comparison_table(self):
        """Table 5: Performance by Patient Type (Symptomatic vs Asymptomatic)"""
        ws = self.wb.create_sheet("5_Performance_by_PatientType")
        
        ws['A1'] = "Table 5: Diagnostic Performance by Patient Type"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Patient Type', 'Test', 'Reference', 'Sensitivity %', 'Specificity %', 
                   'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        for ptype in ['Symptomatic', 'Asmptomatic']:
            ptype_df = self.df[self.df['asymp_symptomatic'] == ptype]
            
            # pfHRP2 vs qPCR
            test_pos = ptype_df['pfhrp2_species'].str.contains('Positive', na=False)
            ref_pos = ptype_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=ptype)
            ws.cell(row=row, column=2, value="pfHRP2 RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(ptype_df))
            row += 1
            
            # pLDH vs qPCR
            test_pos = ptype_df['pldh_species'].str.contains('Positive', na=False)
            ref_pos = ptype_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=ptype)
            ws.cell(row=row, column=2, value="pLDH RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(ptype_df))
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Patient type comparison table created")
    
    def create_level_comparison_table(self):
        """Table 6: Performance by Level (Community vs Health Center)"""
        ws = self.wb.create_sheet("6_Performance_by_Level")
        
        ws['A1'] = "Table 6: Diagnostic Performance by Level"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Level', 'Test', 'Reference', 'Sensitivity %', 'Specificity %', 
                   'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        for level in ['Community', 'Health Center']:
            level_df = self.df[self.df['level'] == level]
            
            # pfHRP2 vs qPCR
            test_pos = level_df['pfhrp2_species'].str.contains('Positive', na=False)
            ref_pos = level_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=level)
            ws.cell(row=row, column=2, value="pfHRP2 RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(level_df))
            row += 1
            
            # pLDH vs qPCR
            test_pos = level_df['pldh_species'].str.contains('Positive', na=False)
            ref_pos = level_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=level)
            ws.cell(row=row, column=2, value="pLDH RDT")
            ws.cell(row=row, column=3, value="qPCR")
            ws.cell(row=row, column=4, value=round(sens, 2))
            ws.cell(row=row, column=5, value=round(spec, 2))
            ws.cell(row=row, column=6, value=round(acc, 2))
            ws.cell(row=row, column=7, value=len(level_df))
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Level comparison table created")
    
    def create_demographics_table(self):
        """Table 7: Demographics Summary"""
        ws = self.wb.create_sheet("7_Demographics")
        
        ws['A1'] = "Table 7: Patient Demographics"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Characteristic', 'Category', 'N', 'Percentage']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        total = len(self.df)
        
        # Age statistics
        ws.cell(row=row, column=1, value="Age (years)")
        ws.cell(row=row, column=2, value=f"Mean ± SD")
        ws.cell(row=row, column=3, value=f"{self.df['age'].mean():.1f} ± {self.df['age'].std():.1f}")
        ws.cell(row=row, column=4, value="")
        row += 1
        
        ws.cell(row=row, column=1, value="")
        ws.cell(row=row, column=2, value=f"Median (IQR)")
        ws.cell(row=row, column=3, value=f"{self.df['age'].median():.0f} ({self.df['age'].quantile(0.25):.0f}-{self.df['age'].quantile(0.75):.0f})")
        ws.cell(row=row, column=4, value="")
        row += 1
        
        # Age groups
        ws.cell(row=row, column=1, value="Age Group")
        for age_grp, count in self.df['age_group'].value_counts().sort_index().items():
            ws.cell(row=row, column=2, value=str(age_grp))
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # Sex
        ws.cell(row=row, column=1, value="Sex")
        for sex, count in self.df['sex'].value_counts().items():
            ws.cell(row=row, column=2, value=sex)
            ws.cell(row=row, column=3, value=count)
            ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Demographics table created")
    
    def create_species_distribution_table(self):
        """Table 8: Species Distribution by Diagnostic Method"""
        ws = self.wb.create_sheet("8_Species_Distribution")
        
        ws['A1'] = "Table 8: Malaria Species Distribution by Diagnostic Method"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Diagnostic Method', 'Species', 'N', 'Percentage']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        total = len(self.df)
        
        # For each diagnostic method
        for method, col_name in [('pfHRP2 RDT', 'pfhrp2_species'),
                                  ('pLDH RDT', 'pldh_species'),
                                  ('Microscopy', 'mic_species'),
                                  ('qPCR', 'qpcr_species')]:
            ws.cell(row=row, column=1, value=method)
            for species, count in self.df[col_name].value_counts().items():
                ws.cell(row=row, column=2, value=species)
                ws.cell(row=row, column=3, value=count)
                ws.cell(row=row, column=4, value=f"{count/total*100:.2f}%")
                row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Species distribution table created")
    
    def create_symptoms_analysis_table(self):
        """Table 9: Clinical Symptoms Analysis"""
        ws = self.wb.create_sheet("9_Symptoms_Analysis")
        
        ws['A1'] = "Table 9: Clinical Symptoms Prevalence"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Symptom', 'Present (N)', 'Present (%)', 'Absent (N)', 'Absent (%)']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        symptom_cols = ['fever', 'headache', 'lassitude', 'fatigue', 
                        'abdominaldiscomfort', 'perspirationsweating', 
                        'muscleampJointaches', 'shakingchill', 'anorexiavomiting']
        
        symptom_names = {
            'fever': 'Fever',
            'headache': 'Headache',
            'lassitude': 'Lassitude',
            'fatigue': 'Fatigue',
            'abdominaldiscomfort': 'Abdominal Discomfort',
            'perspirationsweating': 'Perspiration/Sweating',
            'muscleampJointaches': 'Muscle/Joint Aches',
            'shakingchill': 'Shaking/Chill',
            'anorexiavomiting': 'Anorexia/Vomiting'
        }
        
        for col in symptom_cols:
            if col in self.df.columns:
                yes_count = (self.df[col] == 'Yes').sum()
                no_count = (self.df[col] == 'No').sum()
                total_responses = yes_count + no_count
                
                ws.cell(row=row, column=1, value=symptom_names.get(col, col))
                ws.cell(row=row, column=2, value=yes_count)
                ws.cell(row=row, column=3, value=f"{yes_count/total_responses*100:.2f}%" if total_responses > 0 else "N/A")
                ws.cell(row=row, column=4, value=no_count)
                ws.cell(row=row, column=5, value=f"{no_count/total_responses*100:.2f}%" if total_responses > 0 else "N/A")
                row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Symptoms analysis table created")
    
    def create_parasite_density_table(self):
        """Table 10: Parasite Density Analysis"""
        ws = self.wb.create_sheet("10_Parasite_Density")
        
        ws['A1'] = "Table 10: Parasite Density Analysis"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Category', 'N', 'Mean', 'Median', 'Min', 'Max', 'SD']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        # Overall
        density_data = self.df['mic_parasite_density'].dropna()
        ws.cell(row=row, column=1, value="Overall")
        ws.cell(row=row, column=2, value=len(density_data))
        ws.cell(row=row, column=3, value=round(density_data.mean(), 2))
        ws.cell(row=row, column=4, value=round(density_data.median(), 2))
        ws.cell(row=row, column=5, value=round(density_data.min(), 2))
        ws.cell(row=row, column=6, value=round(density_data.max(), 2))
        ws.cell(row=row, column=7, value=round(density_data.std(), 2))
        row += 1
        
        # By species (from microscopy)
        for species in ['P. falciparum Positive', 'P. vivax Positive', 'Mixed Infection']:
            species_df = self.df[self.df['mic_species'] == species]
            density_data = species_df['mic_parasite_density'].dropna()
            
            if len(density_data) > 0:
                ws.cell(row=row, column=1, value=species)
                ws.cell(row=row, column=2, value=len(density_data))
                ws.cell(row=row, column=3, value=round(density_data.mean(), 2))
                ws.cell(row=row, column=4, value=round(density_data.median(), 2))
                ws.cell(row=row, column=5, value=round(density_data.min(), 2))
                ws.cell(row=row, column=6, value=round(density_data.max(), 2))
                ws.cell(row=row, column=7, value=round(density_data.std(), 2))
                row += 1
        
        # By patient type
        for ptype in ['Symptomatic', 'Asmptomatic']:
            ptype_df = self.df[self.df['asymp_symptomatic'] == ptype]
            density_data = ptype_df['mic_parasite_density'].dropna()
            
            if len(density_data) > 0:
                ws.cell(row=row, column=1, value=f"{ptype} Patients")
                ws.cell(row=row, column=2, value=len(density_data))
                ws.cell(row=row, column=3, value=round(density_data.mean(), 2))
                ws.cell(row=row, column=4, value=round(density_data.median(), 2))
                ws.cell(row=row, column=5, value=round(density_data.min(), 2))
                ws.cell(row=row, column=6, value=round(density_data.max(), 2))
                ws.cell(row=row, column=7, value=round(density_data.std(), 2))
                row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Parasite density table created")
    
    def create_parasite_stage_table(self):
        """Table 11: Parasite Stage Distribution"""
        ws = self.wb.create_sheet("11_Parasite_Stage")
        
        ws['A1'] = "Table 11: Parasite Stage Distribution"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Parasite Stage', 'N', 'Percentage']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        # Filter out empty and '.' values
        stage_data = self.df[
            (self.df['parasite_stage'].notna()) & 
            (self.df['parasite_stage'] != '') & 
            (self.df['parasite_stage'] != '.')
        ]
        
        total_with_stage = len(stage_data)
        
        for stage, count in stage_data['parasite_stage'].value_counts().items():
            ws.cell(row=row, column=1, value=stage)
            ws.cell(row=row, column=2, value=count)
            ws.cell(row=row, column=3, value=f"{count/total_with_stage*100:.2f}%")
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Parasite stage table created")
    
    def create_cross_tabulation_tables(self):
        """Table 12-15: Cross-tabulation tables for each diagnostic comparison"""
        
        # pfHRP2 vs Microscopy
        ws = self.wb.create_sheet("12_pfHRP2_vs_Microscopy")
        ws['A1'] = "Table 12: pfHRP2 RDT vs Microscopy Cross-tabulation"
        ws['A1'].font = Font(bold=True, size=14)
        
        ct = pd.crosstab(
            self.df['pfhrp2_species'], 
            self.df['mic_species'], 
            margins=True, 
            margins_name='Total'
        )
        
        for r_idx, row in enumerate(dataframe_to_rows(ct, index=True, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx+2, column=c_idx, value=value)
                if r_idx <= 2:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
        
        # pLDH vs Microscopy
        ws = self.wb.create_sheet("13_pLDH_vs_Microscopy")
        ws['A1'] = "Table 13: pLDH RDT vs Microscopy Cross-tabulation"
        ws['A1'].font = Font(bold=True, size=14)
        
        ct = pd.crosstab(
            self.df['pldh_species'], 
            self.df['mic_species'], 
            margins=True, 
            margins_name='Total'
        )
        
        for r_idx, row in enumerate(dataframe_to_rows(ct, index=True, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx+2, column=c_idx, value=value)
                if r_idx <= 2:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
        
        # pfHRP2 vs qPCR
        ws = self.wb.create_sheet("14_pfHRP2_vs_qPCR")
        ws['A1'] = "Table 14: pfHRP2 RDT vs qPCR Cross-tabulation"
        ws['A1'].font = Font(bold=True, size=14)
        
        ct = pd.crosstab(
            self.df['pfhrp2_species'], 
            self.df['qpcr_species'], 
            margins=True, 
            margins_name='Total'
        )
        
        for r_idx, row in enumerate(dataframe_to_rows(ct, index=True, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx+2, column=c_idx, value=value)
                if r_idx <= 2:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
        
        # pLDH vs qPCR
        ws = self.wb.create_sheet("15_pLDH_vs_qPCR")
        ws['A1'] = "Table 15: pLDH RDT vs qPCR Cross-tabulation"
        ws['A1'].font = Font(bold=True, size=14)
        
        ct = pd.crosstab(
            self.df['pldh_species'], 
            self.df['qpcr_species'], 
            margins=True, 
            margins_name='Total'
        )
        
        for r_idx, row in enumerate(dataframe_to_rows(ct, index=True, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx+2, column=c_idx, value=value)
                if r_idx <= 2:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
        
        print("✓ Cross-tabulation tables created")
    
    def create_site_season_breakdown(self):
        """Table 16: Site and Season Breakdown"""
        ws = self.wb.create_sheet("16_Site_Season_Breakdown")
        
        ws['A1'] = "Table 16: Sample Distribution by Site and Season"
        ws['A1'].font = Font(bold=True, size=14)
        
        # Create pivot table
        pivot = pd.crosstab(
            self.df['hc'], 
            self.df['season'], 
            margins=True, 
            margins_name='Total'
        )
        
        for r_idx, row in enumerate(dataframe_to_rows(pivot, index=True, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx+2, column=c_idx, value=value)
                if r_idx <= 2:
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Site-season breakdown table created")
    
    def create_agreement_analysis_table(self):
        """Table 17: Agreement Between Diagnostic Methods"""
        ws = self.wb.create_sheet("17_Agreement_Analysis")
        
        ws['A1'] = "Table 17: Agreement Between Diagnostic Methods"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Comparison', 'Agreement (N)', 'Agreement (%)', 'Disagreement (N)', 
                   'Disagreement (%)', 'Total']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        comparisons = [
            ('pfHRP2 vs Microscopy', 'pfhrp2_species', 'mic_species'),
            ('pfHRP2 vs qPCR', 'pfhrp2_species', 'qpcr_species'),
            ('pLDH vs Microscopy', 'pldh_species', 'mic_species'),
            ('pLDH vs qPCR', 'pldh_species', 'qpcr_species'),
            ('Microscopy vs qPCR', 'mic_species', 'qpcr_species')
        ]
        
        for comp_name, col1, col2 in comparisons:
            agreement = (self.df[col1] == self.df[col2]).sum()
            disagreement = (self.df[col1] != self.df[col2]).sum()
            total = agreement + disagreement
            
            ws.cell(row=row, column=1, value=comp_name)
            ws.cell(row=row, column=2, value=agreement)
            ws.cell(row=row, column=3, value=f"{agreement/total*100:.2f}%")
            ws.cell(row=row, column=4, value=disagreement)
            ws.cell(row=row, column=5, value=f"{disagreement/total*100:.2f}%")
            ws.cell(row=row, column=6, value=total)
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Agreement analysis table created")
    
    def create_age_stratified_performance(self):
        """Table 18: Performance by Age Group"""
        ws = self.wb.create_sheet("18_Performance_by_Age")
        
        ws['A1'] = "Table 18: Diagnostic Performance by Age Group"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Age Group', 'Test', 'Sensitivity %', 'Specificity %', 'Accuracy %', 'N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        age_groups = ['<2', '3–5', '6–9', '10–19', '20–29', '30–39', '40–49', '50–59', '≥60']
        
        for age_grp in age_groups:
            age_df = self.df[self.df['age_group'] == age_grp]
            
            if len(age_df) == 0:
                continue
            
            # pLDH vs qPCR (primary test)
            test_pos = age_df['pldh_species'].str.contains('Positive', na=False)
            ref_pos = age_df['qpcr_species'].str.contains('Positive', na=False)
            
            tp = ((test_pos) & (ref_pos)).sum()
            tn = ((~test_pos) & (~ref_pos)).sum()
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            
            sens = (tp / (tp + fn) * 100) if (tp + fn) > 0 else 0
            spec = (tn / (tn + fp) * 100) if (tn + fp) > 0 else 0
            acc = ((tp + tn) / (tp + tn + fp + fn) * 100) if (tp + tn + fp + fn) > 0 else 0
            
            ws.cell(row=row, column=1, value=age_grp)
            ws.cell(row=row, column=2, value="pLDH RDT vs qPCR")
            ws.cell(row=row, column=3, value=round(sens, 2))
            ws.cell(row=row, column=4, value=round(spec, 2))
            ws.cell(row=row, column=5, value=round(acc, 2))
            ws.cell(row=row, column=6, value=len(age_df))
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Age-stratified performance table created")
    
    def create_positivity_rates_table(self):
        """Table 19: Positivity Rates by Method and Subgroup"""
        ws = self.wb.create_sheet("19_Positivity_Rates")
        
        ws['A1'] = "Table 19: Malaria Positivity Rates by Diagnostic Method"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Subgroup', 'Category', 'pfHRP2 +', 'pLDH +', 'Microscopy +', 
                   'qPCR +', 'Total N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        # Overall
        total = len(self.df)
        ws.cell(row=row, column=1, value="Overall")
        ws.cell(row=row, column=2, value="All")
        ws.cell(row=row, column=3, value=f"{(self.df['pfhrp2_species'].str.contains('Positive', na=False).sum()/total*100):.2f}%")
        ws.cell(row=row, column=4, value=f"{(self.df['pldh_species'].str.contains('Positive', na=False).sum()/total*100):.2f}%")
        ws.cell(row=row, column=5, value=f"{(self.df['mic_species'].str.contains('Positive', na=False).sum()/total*100):.2f}%")
        ws.cell(row=row, column=6, value=f"{(self.df['qpcr_species'].str.contains('Positive', na=False).sum()/total*100):.2f}%")
        ws.cell(row=row, column=7, value=total)
        row += 1
        
        # By Site
        for site in self.df['hc'].unique():
            if pd.isna(site):
                continue
            site_df = self.df[self.df['hc'] == site]
            n = len(site_df)
            
            ws.cell(row=row, column=1, value="Site")
            ws.cell(row=row, column=2, value=site)
            ws.cell(row=row, column=3, value=f"{(site_df['pfhrp2_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=4, value=f"{(site_df['pldh_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=5, value=f"{(site_df['mic_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=6, value=f"{(site_df['qpcr_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=7, value=n)
            row += 1
        
        # By Season
        for season in ['Major Transmission', 'Minor Transmission']:
            season_df = self.df[self.df['season'] == season]
            n = len(season_df)
            
            ws.cell(row=row, column=1, value="Season")
            ws.cell(row=row, column=2, value=season)
            ws.cell(row=row, column=3, value=f"{(season_df['pfhrp2_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=4, value=f"{(season_df['pldh_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=5, value=f"{(season_df['mic_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=6, value=f"{(season_df['qpcr_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=7, value=n)
            row += 1
        
        # By Patient Type
        for ptype in ['Symptomatic', 'Asmptomatic']:
            ptype_df = self.df[self.df['asymp_symptomatic'] == ptype]
            n = len(ptype_df)
            
            ws.cell(row=row, column=1, value="Patient Type")
            ws.cell(row=row, column=2, value=ptype)
            ws.cell(row=row, column=3, value=f"{(ptype_df['pfhrp2_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=4, value=f"{(ptype_df['pldh_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=5, value=f"{(ptype_df['mic_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=6, value=f"{(ptype_df['qpcr_species'].str.contains('Positive', na=False).sum()/n*100):.2f}%")
            ws.cell(row=row, column=7, value=n)
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ Positivity rates table created")
    
    def create_false_results_analysis(self):
        """Table 20: False Positive and False Negative Analysis"""
        ws = self.wb.create_sheet("20_False_Results_Analysis")
        
        ws['A1'] = "Table 20: False Positive and False Negative Cases"
        ws['A1'].font = Font(bold=True, size=14)
        
        headers = ['Test vs Reference', 'False Positives (N)', 'FP Rate %', 
                   'False Negatives (N)', 'FN Rate %', 'Total N']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
        
        row = 4
        
        comparisons = [
            ('pfHRP2 vs Microscopy', 'pfhrp2_species', 'mic_species'),
            ('pfHRP2 vs qPCR', 'pfhrp2_species', 'qpcr_species'),
            ('pLDH vs Microscopy', 'pldh_species', 'mic_species'),
            ('pLDH vs qPCR', 'pldh_species', 'qpcr_species')
        ]
        
        for comp_name, test_col, ref_col in comparisons:
            test_pos = self.df[test_col].str.contains('Positive', na=False)
            ref_pos = self.df[ref_col].str.contains('Positive', na=False)
            
            fp = ((test_pos) & (~ref_pos)).sum()
            fn = ((~test_pos) & (ref_pos)).sum()
            total = len(self.df)
            
            ws.cell(row=row, column=1, value=comp_name)
            ws.cell(row=row, column=2, value=fp)
            ws.cell(row=row, column=3, value=f"{fp/total*100:.2f}%")
            ws.cell(row=row, column=4, value=fn)
            ws.cell(row=row, column=5, value=f"{fn/total*100:.2f}%")
            ws.cell(row=row, column=6, value=total)
            row += 1
        
        # Auto-adjust columns
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(cell.value)
                except:
                    pass
            ws.column_dimensions[column].width = max_length + 2
        
        print("✓ False results analysis table created")
    
    def save_workbook(self, output_file):
        """Save the workbook to file"""
        self.wb.save(output_file)
        print(f"\n✓ Analysis complete! File saved: {output_file}")
    
    def run_full_analysis(self, output_file="Malaria_Analysis_Results.xlsx"):
        """Run complete analysis and generate all tables"""
        print("\n" + "="*70)
        print("MALARIA DIAGNOSTIC PERFORMANCE ANALYSIS TOOLKIT")
        print("="*70 + "\n")
        
        self.load_data()
        
        print("\nGenerating tables...")
        print("-" * 70)
        
        self.create_summary_table()
        self.create_diagnostic_performance_table()
        self.create_site_comparison_table()
        self.create_season_comparison_table()
        self.create_patient_type_comparison_table()
        self.create_level_comparison_table()
        self.create_demographics_table()
        self.create_species_distribution_table()
        self.create_symptoms_analysis_table()
        self.create_parasite_density_table()
        self.create_parasite_stage_table()
        self.create_cross_tabulation_tables()
        self.create_site_season_breakdown()
        self.create_agreement_analysis_table()
        self.create_age_stratified_performance()
        self.create_positivity_rates_table()
        self.create_false_results_analysis()
        
        self.save_workbook(output_file)
        
        print("\n" + "="*70)
        print("ANALYSIS SUMMARY")
        print("="*70)
        print(f"Total records analyzed: {len(self.df)}")
        print(f"Total tables generated: {len(self.wb.sheetnames)}")
        print(f"Output file: {output_file}")
        print("="*70 + "\n")


def main():
    """Main execution function"""
    # File path
    csv_file = "/vercel/sandbox/uploads/5343_121125_v3_clnd.csv"
    output_file = "/vercel/sandbox/Malaria_Diagnostic_Analysis_Results.xlsx"
    
    # Create toolkit instance and run analysis
    toolkit = MalariaAnalysisToolkit(csv_file)
    toolkit.run_full_analysis(output_file)
    
    print("✓ All tables have been generated successfully!")
    print(f"✓ Please check the file: {output_file}")


if __name__ == "__main__":
    main()
