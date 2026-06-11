import pandas as pd
import os
from pathlib import Path
from typing import Dict, List, Tuple, Any, Optional
import json
from datetime import datetime
import logging


# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class DataFileCheckerCorrector:
    """
    Comprehensive utility to validate, identify issues, correct, and export CSV/Excel files.
    """
    
    def __init__(self, file_path: str, output_dir: str = "corrected_files"):
        """
        Initialize the checker and corrector.
        
        Args:
            file_path (str): Path to the CSV or Excel file
            output_dir (str): Directory to save corrected files
        """
        self.file_path = file_path
        self.file_extension = Path(file_path).suffix.lower()
        self.file_name = Path(file_path).stem
        self.output_dir = output_dir
        self.df = None
        self.df_original = None
        self.corrections_log = {
            'timestamp': datetime.now().isoformat(),
            'file': file_path,
            'corrections': []
        }
        
        # Create output directory if it doesn't exist
        os.makedirs(output_dir, exist_ok=True)
    
    # ==================== VALIDATION ====================
    
    def is_valid_file(self) -> bool:
        """Check if file exists and has valid extension."""
        if not os.path.exists(self.file_path):
            logger.error(f"File '{self.file_path}' does not exist.")
            return False
        
        if self.file_extension not in ['.csv', '.xlsx', '.xls']:
            logger.error(f"File must be CSV or Excel format. Got: {self.file_extension}")
            return False
        
        logger.info(f"✓ File validation passed: {self.file_path}")
        return True
    
    def load_file(self) -> bool:
        """Load the CSV or Excel file."""
        try:
            if self.file_extension == '.csv':
                self.df = pd.read_csv(self.file_path)
            elif self.file_extension in ['.xlsx', '.xls']:
                self.df = pd.read_excel(self.file_path)
            
            # Keep original for comparison
            self.df_original = self.df.copy()
            logger.info(f"✓ File loaded successfully: {self.file_path}")
            return True
        except Exception as e:
            logger.error(f"Error loading file: {str(e)}")
            return False
    
    # ==================== ISSUE IDENTIFICATION ====================
    
    def check_missing_values(self) -> Dict[str, int]:
        """Identify missing values in the file."""
        if self.df is None:
            return {}
        
        missing = self.df.isnull().sum()
        missing_dict = missing[missing > 0].to_dict()
        
        if missing_dict:
            logger.warning(f"⚠ Found missing values in {len(missing_dict)} column(s)")
        
        return missing_dict
    
    def check_duplicates(self) -> Dict[str, Any]:
        """Identify duplicate rows."""
        if self.df is None:
            return {}
        
        duplicates = self.df.duplicated().sum()
        duplicate_dict = {
            'total_duplicates': duplicates,
            'duplicate_percentage': round((duplicates / len(self.df)) * 100, 2) if len(self.df) > 0 else 0
        }
        
        if duplicates > 0:
            logger.warning(f"⚠ Found {duplicates} duplicate row(s)")
        
        return duplicate_dict
    
    def check_whitespace_issues(self) -> Dict[str, List[str]]:
        """Identify columns with leading/trailing whitespace."""
        if self.df is None:
            return {}
        
        issues = {}
        for col in self.df.select_dtypes(include=['object']).columns:
            if self.df[col].dtype == 'object':
                has_whitespace = self.df[col].astype(str).str.strip() != self.df[col].astype(str)
                if has_whitespace.any():
                    issues[col] = f"{has_whitespace.sum()} cells with whitespace issues"
        
        if issues:
            logger.warning(f"⚠ Found whitespace issues in {len(issues)} column(s)")
        
        return issues
    
    def check_data_type_inconsistencies(self) -> Dict[str, List[str]]:
        """Identify potential data type issues."""
        if self.df is None:
            return {}
        
        issues = {}
        
        for col in self.df.columns:
            non_null = self.df[col].dropna()
            if len(non_null) == 0:
                continue
            
            # Check if numeric column has non-numeric values
            if pd.api.types.is_numeric_dtype(self.df[col]):
                try:
                    pd.to_numeric(self.df[col], errors='coerce')
                except:
                    issues[col] = "Mixed numeric/non-numeric values"
        
        if issues:
            logger.warning(f"⚠ Found data type inconsistencies in {len(issues)} column(s)")
        
        return issues
    
    def check_empty_columns(self) -> List[str]:
        """Identify completely empty columns."""
        if self.df is None:
            return []
        
        empty_cols = [col for col in self.df.columns if self.df[col].isnull().all()]
        
        if empty_cols:
            logger.warning(f"⚠ Found {len(empty_cols)} completely empty column(s)")
        
        return empty_cols
    
    def check_empty_rows(self) -> int:
        """Identify completely empty rows."""
        if self.df is None:
            return 0
        
        empty_rows = self.df.isnull().all(axis=1).sum()
        
        if empty_rows > 0:
            logger.warning(f"⚠ Found {empty_rows} completely empty row(s)")
        
        return empty_rows
    
    def check_duplicate_columns(self) -> List[Tuple[str, str]]:
        """Identify duplicate columns."""
        if self.df is None:
            return []
        
        duplicates = []
        cols = self.df.columns.tolist()
        
        for i, col1 in enumerate(cols):
            for col2 in cols[i+1:]:
                if self.df[col1].equals(self.df[col2]):
                    duplicates.append((col1, col2))
        
        if duplicates:
            logger.warning(f"⚠ Found {len(duplicates)} duplicate column(s)")
        
        return duplicates
    
    def identify_all_issues(self) -> Dict[str, Any]:
        """Identify all issues in the file."""
        logger.info("Starting issue identification...")
        
        issues = {
            'missing_values': self.check_missing_values(),
            'duplicates': self.check_duplicates(),
            'whitespace_issues': self.check_whitespace_issues(),
            'data_type_inconsistencies': self.check_data_type_inconsistencies(),
            'empty_columns': self.check_empty_columns(),
            'empty_rows': self.check_empty_rows(),
            'duplicate_columns': self.check_duplicate_columns()
        }
        
        logger.info("✓ Issue identification complete")
        return issues
    
    # ==================== DATA CORRECTION ====================
    
    def fix_missing_values(self, strategy: str = 'drop', fill_value: Any = None) -> int:
        """
        Fix missing values.
        
        Args:
            strategy (str): 'drop' (remove rows), 'fill' (fill with value), 'forward_fill', 'backward_fill'
            fill_value: Value to fill with (used with 'fill' strategy)
        
        Returns:
            int: Number of missing values fixed
        """
        if self.df is None:
            return 0
        
        before_count = self.df.isnull().sum().sum()
        
        if strategy == 'drop':
            self.df = self.df.dropna()
            self.corrections_log['corrections'].append(f"Dropped rows with missing values")
        elif strategy == 'fill':
            self.df = self.df.fillna(fill_value)
            self.corrections_log['corrections'].append(f"Filled missing values with: {fill_value}")
        elif strategy == 'forward_fill':
            self.df = self.df.fillna(method='ffill')
            self.corrections_log['corrections'].append(f"Forward filled missing values")
        elif strategy == 'backward_fill':
            self.df = self.df.fillna(method='bfill')
            self.corrections_log['corrections'].append(f"Backward filled missing values")
        
        after_count = self.df.isnull().sum().sum()
        fixed = before_count - after_count
        
        logger.info(f"✓ Fixed {fixed} missing values using '{strategy}' strategy")
        return fixed
    
    def remove_duplicate_rows(self, subset: Optional[List[str]] = None, keep: str = 'first') -> int:
        """
        Remove duplicate rows.
        
        Args:
            subset: Columns to consider for duplicates (None = all columns)
            keep: 'first', 'last', or False (remove all duplicates)
        
        Returns:
            int: Number of rows removed
        """
        if self.df is None:
            return 0
        
        before_count = len(self.df)
        self.df = self.df.drop_duplicates(subset=subset, keep=keep)
        after_count = len(self.df)
        removed = before_count - after_count
        
        self.corrections_log['corrections'].append(f"Removed {removed} duplicate rows")
        logger.info(f"✓ Removed {removed} duplicate rows")
        
        return removed
    
    def fix_whitespace(self) -> int:
        """Fix leading/trailing whitespace in string columns."""
        if self.df is None:
            return 0
        
        fixed_count = 0
        
        for col in self.df.select_dtypes(include=['object']).columns:
            before = self.df[col].astype(str)
            self.df[col] = self.df[col].astype(str).str.strip()
            after = self.df[col].astype(str)
            
            if not before.equals(after):
                fixed_count += (before != after).sum()
        
        if fixed_count > 0:
            self.corrections_log['corrections'].append(f"Fixed whitespace in {fixed_count} cells")
            logger.info(f"✓ Fixed whitespace in {fixed_count} cells")
        
        return fixed_count
    
    def remove_empty_columns(self) -> int:
        """Remove completely empty columns."""
        if self.df is None:
            return 0
        
        before_cols = len(self.df.columns)
        self.df = self.df.dropna(axis=1, how='all')
        after_cols = len(self.df.columns)
        removed = before_cols - after_cols
        
        if removed > 0:
            self.corrections_log['corrections'].append(f"Removed {removed} empty columns")
            logger.info(f"✓ Removed {removed} empty columns")
        
        return removed
    
    def remove_empty_rows(self) -> int:
        """Remove completely empty rows."""
        if self.df is None:
            return 0
        
        before_count = len(self.df)
        self.df = self.df.dropna(how='all')
        after_count = len(self.df)
        removed = before_count - after_count
        
        if removed > 0:
            self.corrections_log['corrections'].append(f"Removed {removed} empty rows")
            logger.info(f"✓ Removed {removed} empty rows")
        
        return removed
    
    def remove_duplicate_columns(self) -> int:
        """Remove duplicate columns, keeping the first occurrence."""
        if self.df is None:
            return 0
        
        before_cols = len(self.df.columns)
        self.df = self.df.loc[:, ~self.df.columns.duplicated(keep='first')]
        after_cols = len(self.df.columns)
        removed = before_cols - after_cols
        
        if removed > 0:
            self.corrections_log['corrections'].append(f"Removed {removed} duplicate columns")
            logger.info(f"✓ Removed {removed} duplicate columns")
        
        return removed
    
    def standardize_column_names(self) -> int:
        """Standardize column names (lowercase, replace spaces with underscores)."""
        if self.df is None:
            return 0
        
        before = list(self.df.columns)
        self.df.columns = self.df.columns.str.lower().str.replace(' ', '_').str.replace('[^a-z0-9_]', '', regex=True)
        after = list(self.df.columns)
        
        if before != after:
            self.corrections_log['corrections'].append(f"Standardized column names")
            logger.info(f"✓ Standardized column names")
            return len([b for b, a in zip(before, after) if b != a])
        
        return 0
    
    def convert_data_types(self, type_map: Optional[Dict[str, str]] = None) -> int:
        """
        Convert data types for specified columns.
        
        Args:
            type_map: Dictionary of column names to data types
        
        Returns:
            int: Number of columns converted
        """
        if self.df is None or type_map is None:
            return 0
        
        converted = 0
        
        for col, dtype in type_map.items():
            if col in self.df.columns:
                try:
                    self.df[col] = self.df[col].astype(dtype)
                    converted += 1
                except Exception as e:
                    logger.warning(f"Could not convert {col} to {dtype}: {str(e)}")
        
        if converted > 0:
            self.corrections_log['corrections'].append(f"Converted {converted} columns to specified data types")
            logger.info(f"✓ Converted {converted} column(s) to specified data types")
        
        return converted
    
    def auto_correct_all(self) -> Dict[str, int]:
        """Apply all corrections automatically."""
        logger.info("Starting automatic corrections...")
        
        results = {
            'empty_rows_removed': self.remove_empty_rows(),
            'empty_columns_removed': self.remove_empty_columns(),
            'duplicate_rows_removed': self.remove_duplicate_rows(),
            'duplicate_columns_removed': self.remove_duplicate_columns(),
            'whitespace_fixed': self.fix_whitespace(),
            'missing_values_dropped': self.fix_missing_values(strategy='drop'),
            'column_names_standardized': self.standardize_column_names()
        }
        
        logger.info("✓ Automatic corrections complete")
        return results
    
    # ==================== EXPORT ====================
    
    def export_corrected_file(self, format: str = 'csv', filename: Optional[str] = None) -> str:
        """
        Export corrected data to a new file.
        
        Args:
            format (str): 'csv', 'xlsx', or 'both'
            filename (str): Custom filename (without extension)
        
        Returns:
            str: Path to exported file
        """
        if self.df is None:
            logger.error("No data to export. Load and correct file first.")
            return ""
        
        if filename is None:
            filename = f"{self.file_name}_corrected"
        
        file_paths = []
        
        if format in ['csv', 'both']:
            csv_path = os.path.join(self.output_dir, f"{filename}.csv")
            self.df.to_csv(csv_path, index=False)
            file_paths.append(csv_path)
            logger.info(f"✓ Exported corrected CSV: {csv_path}")
        
        if format in ['xlsx', 'both']:
            xlsx_path = os.path.join(self.output_dir, f"{filename}.xlsx")
            self.df.to_excel(xlsx_path, index=False)
            file_paths.append(xlsx_path)
            logger.info(f"✓ Exported corrected Excel: {xlsx_path}")
        
        return file_paths[0] if len(file_paths) == 1 else file_paths
    
    def export_correction_report(self) -> str:
        """Export a detailed correction report."""
        report_path = os.path.join(self.output_dir, f"{self.file_name}_correction_report.json")
        
        with open(report_path, 'w') as f:
            json.dump(self.corrections_log, f, indent=2)
        
        logger.info(f"✓ Exported correction report: {report_path}")
        return report_path
    
    # ==================== REPORTING ====================
    
    def generate_full_report(self) -> Dict[str, Any]:
        """Generate a comprehensive report."""
        if self.df is None:
            return {}
        
        return {
            'file_info': {
                'original_file': self.file_path,
                'rows': len(self.df_original) if self.df_original is not None else 0,
                'columns': len(self.df_original.columns) if self.df_original is not None else 0,
                'file_size_kb': os.path.getsize(self.file_path) / 1024
            },
            'after_correction': {
                'rows': len(self.df),
                'columns': len(self.df.columns),
                'rows_removed': (len(self.df_original) - len(self.df)) if self.df_original is not None else 0,
                'columns_removed': (len(self.df_original.columns) - len(self.df.columns)) if self.df_original is not None else 0
            },
            'corrections_applied': self.corrections_log['corrections']
        }
    
    def print_report(self) -> None:
        """Print a formatted report."""
        report = self.generate_full_report()
        
        print("\n" + "="*70)
        print("DATA FILE CORRECTION REPORT")
        print("="*70)
        
        print(f"\n📁 FILE INFORMATION:")
        for key, value in report['file_info'].items():
            print(f"   {key}: {value}")
        
        print(f"\n✅ AFTER CORRECTION:")
        for key, value in report['after_correction'].items():
            print(f"   {key}: {value}")
        
        if report['corrections_applied']:
            print(f"\n🔧 CORRECTIONS APPLIED ({len(report['corrections_applied'])}):")
            for i, correction in enumerate(report['corrections_applied'], 1):
                print(f"   {i}. {correction}")
        else:
            print(f"\n✓ No corrections were needed!")
        
        print("\n" + "="*70)


def main():
    """Example usage demonstrating the full workflow."""
    
    # Example file path
    file_path = "sample_data.csv"  # Change this to your actual file
    
    # Initialize checker and corrector
    checker = DataFileCheckerCorrector(file_path)
    
    # Step 1: Validate file
    print("\n[STEP 1] VALIDATING FILE...")
    if not checker.is_valid_file():
        print("File validation failed. Exiting.")
        return
    
    # Step 2: Load file
    print("\n[STEP 2] LOADING FILE...")
    if not checker.load_file():
        print("File loading failed. Exiting.")
        return
    
    # Step 3: Identify issues
    print("\n[STEP 3] IDENTIFYING ISSUES...")
    issues = checker.identify_all_issues()
    
    print("\n📊 ISSUES FOUND:")
    for issue_type, issue_data in issues.items():
        if isinstance(issue_data, dict) and issue_data:
            print(f"   - {issue_type}: {issue_data}")
        elif isinstance(issue_data, list) and issue_data:
            print(f"   - {issue_type}: {issue_data}")
        elif isinstance(issue_data, int) and issue_data > 0:
            print(f"   - {issue_type}: {issue_data}")
    
    # Step 4: Apply corrections
    print("\n[STEP 4] APPLYING CORRECTIONS...")
    corrections = checker.auto_correct_all()
    
    print("\n🔧 CORRECTIONS APPLIED:")
    for correction_type, count in corrections.items():
        if count > 0:
            print(f"   - {correction_type}: {count}")
    
    # Step 5: Export corrected file
    print("\n[STEP 5] EXPORTING CORRECTED FILE...")
    exported_files = checker.export_corrected_file(format='both')
    print(f"   Exported: {exported_files}")
    
    # Step 6: Export report
    print("\n[STEP 6] EXPORTING REPORT...")
    report_path = checker.export_correction_report()
    print(f"   Report: {report_path}")
    
    # Step 7: Print summary
    print("\n[STEP 7] SUMMARY:")
    checker.print_report()


if __name__ == "__main__":
    main()
