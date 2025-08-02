"""
Data Analysis Tool - Pure Data Exploration

A comprehensive tool for analyzing and visualizing datasets with professional reporting.
Features: CSV/Excel support, statistical analysis, multiple visualizations, HTML reports.
"""

import sys
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from pathlib import Path
import warnings
from datetime import datetime
import base64
from io import BytesIO
from scipy import stats
from typing import Dict, List, Tuple, Optional, Union
import logging

warnings.filterwarnings('ignore')

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(message)s')
logger = logging.getLogger(__name__)

# Project paths
PROJECT_ROOT = Path(__file__).parent
DATA_DIR = PROJECT_ROOT / "data"
RESULTS_DIR = PROJECT_ROOT / "results"
REPORTS_DIR = RESULTS_DIR / "reports"
PLOTS_DIR = RESULTS_DIR / "visualizations"
EXPORTS_DIR = RESULTS_DIR / "exports"
CACHE_DIR = RESULTS_DIR / "cache"

# Ensure directories exist
for directory in [REPORTS_DIR, PLOTS_DIR, EXPORTS_DIR, CACHE_DIR]:
    directory.mkdir(parents=True, exist_ok=True)

# Configuration constants
class Config:
    """Configuration constants for the data analyzer."""
    SUPPORTED_FORMATS = ['.csv', '.xlsx', '.xls']
    MAX_COLUMNS_DIST = 9  # Maximum columns for distribution plots
    MAX_COLUMNS_QQ = 6    # Maximum columns for Q-Q plots
    MAX_COLUMNS_CATEGORICAL = 4  # Maximum categorical columns to visualize
    MAX_COLUMNS_GOODNESS = 8  # Maximum columns for goodness-of-fit tests
    DPI = 300             # Plot resolution
    FIGURE_SIZE_LARGE = (18, 6)
    FIGURE_SIZE_MEDIUM = (16, 12)
    FIGURE_SIZE_SMALL = (12, 8)


class DataLoader:
    """Handles loading of different file formats."""
    
    @staticmethod
    def load_dataset(file_path: Path) -> Optional[pd.DataFrame]:
        """Load CSV or Excel dataset with error handling."""
        try:
            file_extension = file_path.suffix.lower()
            
            if file_extension == '.csv':
                df = pd.read_csv(file_path)
            elif file_extension in ['.xlsx', '.xls']:
                df = pd.read_excel(file_path, sheet_name=0)
            else:
                logger.error(f"❌ Unsupported file format: {file_extension}")
                logger.info("   Supported formats: .csv, .xlsx, .xls")
                return None
                
            logger.info(f"✅ Loaded: {file_path.name} ({file_extension.upper()})")
            logger.info(f"📊 Shape: {df.shape[0]} rows × {df.shape[1]} columns")
            return df
            
        except Exception as e:
            logger.error(f"❌ Error loading {file_path}: {e}")
            if "xlrd" in str(e) or "openpyxl" in str(e):
                logger.info("   💡 Tip: You may need to install Excel support: pip install openpyxl xlrd")
            return None


class DataAnalyzer:
    """Core data analysis functionality."""
    
    def __init__(self, df: pd.DataFrame, dataset_name: str):
        self.df = df
        self.dataset_name = dataset_name
        self.info = self._analyze_columns()
    
    def _analyze_columns(self) -> Dict:
        """Analyze column types and basic statistics."""
        numeric_cols = self.df.select_dtypes(include=[np.number]).columns.tolist()
        categorical_cols = self.df.select_dtypes(include=['object', 'category']).columns.tolist()
        datetime_cols = self.df.select_dtypes(include=['datetime64']).columns.tolist()
        
        return {
            'numeric_cols': numeric_cols,
            'categorical_cols': categorical_cols,
            'datetime_cols': datetime_cols,
            'missing_values': self.df.isnull().sum().sum(),
            'duplicates': self.df.duplicated().sum()
        }
    
    def analyze_dataset(self) -> Dict:
        """Perform comprehensive dataset analysis."""
        logger.info(f"\n🔍 Analyzing: {self.dataset_name}")
        logger.info("=" * 60)
        
        self._print_basic_overview()
        self._print_column_types()
        self._print_detailed_column_analysis()
        self._print_missing_values_analysis()
        self._print_duplicates_analysis()
        self._print_statistical_summary()
        self._print_categorical_summary()
        
        return self.info
    
    def _print_basic_overview(self):
        """Print basic dataset overview."""
        memory_usage = self.df.memory_usage(deep=True).sum() / 1024**2
        logger.info(f"📊 Dataset Overview:")
        logger.info(f"   • Shape: {self.df.shape[0]:,} rows × {self.df.shape[1]} columns")
        logger.info(f"   • Memory usage: {memory_usage:.2f} MB")
    
    def _print_column_types(self):
        """Print column type breakdown."""
        logger.info(f"\n📈 Column Types:")
        logger.info(f"   • Numeric: {len(self.info['numeric_cols'])} columns")
        logger.info(f"   • Categorical: {len(self.info['categorical_cols'])} columns")
        logger.info(f"   • DateTime: {len(self.info['datetime_cols'])} columns")
    
    def _print_detailed_column_analysis(self):
        """Print detailed analysis for each column."""
        logger.info(f"\n📋 Detailed Column Analysis:")
        
        for i, col in enumerate(self.df.columns, 1):
            dtype = str(self.df[col].dtype)
            unique_vals = self.df[col].nunique()
            missing_count = self.df[col].isnull().sum()
            missing_pct = (missing_count / len(self.df)) * 100
            
            logger.info(f"\n   {i:2d}. {col}")
            logger.info(f"       Type: {dtype}")
            logger.info(f"       Unique values: {unique_vals:,}")
            logger.info(f"       Missing: {missing_count} ({missing_pct:.1f}%)")
            
            # Additional info based on type
            if col in self.info['numeric_cols'] and self.df[col].dropna().shape[0] > 0:
                self._print_numeric_column_info(col)
            elif col in self.info['categorical_cols'] and self.df[col].dropna().shape[0] > 0:
                self._print_categorical_column_info(col)
    
    def _print_numeric_column_info(self, col: str):
        """Print additional info for numeric columns."""
        min_val = self.df[col].min()
        max_val = self.df[col].max()
        mean_val = self.df[col].mean()
        median_val = self.df[col].median()
        logger.info(f"       Range: {min_val:.2f} to {max_val:.2f}")
        logger.info(f"       Mean: {mean_val:.2f}, Median: {median_val:.2f}")
    
    def _print_categorical_column_info(self, col: str):
        """Print additional info for categorical columns."""
        top_value = self.df[col].mode()[0] if not self.df[col].mode().empty else "N/A"
        top_count = self.df[col].value_counts().iloc[0] if len(self.df[col].value_counts()) > 0 else 0
        top_pct = (top_count / len(self.df[col].dropna())) * 100
        logger.info(f"       Most frequent: '{top_value}' ({top_count} times, {top_pct:.1f}%)")
    
    def _print_missing_values_analysis(self):
        """Print missing values analysis."""
        missing = self.df.isnull().sum()
        total_missing = missing.sum()
        
        logger.info(f"\n🔍 Missing Values Analysis:")
        logger.info(f"   • Total missing values: {total_missing:,}")
        logger.info(f"   • Percentage of total data: {(total_missing / self.df.size) * 100:.2f}%")
        
        if total_missing > 0:
            logger.info(f"   • Columns with missing data (sorted by count):")
            missing_cols = missing[missing > 0].sort_values(ascending=False)
            for col, count in missing_cols.items():
                logger.info(f"     - {col}: {count:,} ({count/len(self.df)*100:.1f}%)")
        else:
            logger.info(f"   ✅ No missing values found!")
    
    def _print_duplicates_analysis(self):
        """Print duplicates analysis."""
        duplicates = self.df.duplicated().sum()
        logger.info(f"\n🔄 Duplicate Analysis:")
        logger.info(f"   • Duplicate rows: {duplicates:,}")
        if duplicates > 0:
            logger.info(f"   • Percentage: {(duplicates/len(self.df)*100):.2f}%")
        else:
            logger.info(f"   ✅ No duplicate rows found!")
    
    def _print_statistical_summary(self):
        """Print statistical summary for numeric columns."""
        if not self.info['numeric_cols']:
            return
            
        logger.info(f"\n📊 Statistical Summary (Numeric Columns):")
        logger.info("-" * 60)
        desc = self.df[self.info['numeric_cols']].describe()
        logger.info(desc)
        
        logger.info(f"\n🔢 Numeric Data Insights:")
        for col in self.info['numeric_cols']:
            self._print_numeric_insights(col)
    
    def _print_numeric_insights(self, col: str):
        """Print insights for a numeric column."""
        non_null_data = self.df[col].dropna()
        if len(non_null_data) <= 1:
            return
            
        skewness = non_null_data.skew()
        
        # Calculate outliers using IQR method
        Q1 = non_null_data.quantile(0.25)
        Q3 = non_null_data.quantile(0.75)
        IQR = Q3 - Q1
        outliers = len(non_null_data[(non_null_data < (Q1 - 1.5 * IQR)) | 
                                   (non_null_data > (Q3 + 1.5 * IQR))])
        outlier_pct = (outliers / len(non_null_data)) * 100
        
        skew_desc = ('right-skewed' if skewness > 0.5 else 
                    'left-skewed' if skewness < -0.5 else 'roughly symmetric')
        
        logger.info(f"   • {col}:")
        logger.info(f"     - Skewness: {skewness:.3f} ({skew_desc})")
        logger.info(f"     - Outliers: {outliers} ({outlier_pct:.1f}%)")
    
    def _print_categorical_summary(self):
        """Print categorical data summary."""
        if not self.info['categorical_cols']:
            return
            
        logger.info(f"\n📂 Categorical Data Summary:")
        logger.info("-" * 60)
        
        for col in self.info['categorical_cols']:
            logger.info(f"\n   📁 {col}:")
            value_counts = self.df[col].value_counts()
            total_vals = len(self.df[col].dropna())
            
            logger.info(f"      • {len(value_counts)} unique values")
            if len(value_counts) > 0:
                logger.info(f"      • Most frequent values:")
                for i, (value, count) in enumerate(value_counts.head(5).items()):
                    percentage = (count / total_vals) * 100 if total_vals > 0 else 0
                    logger.info(f"        {i+1}. '{value}': {count:,} ({percentage:.1f}%)")
                
                if len(value_counts) > 5:
                    logger.info(f"        ... and {len(value_counts) - 5} more unique values")


class VisualizationEngine:
    """Handles all visualization generation."""
    
    def __init__(self, df: pd.DataFrame, dataset_name: str, info: Dict):
        self.df = df
        self.dataset_name = dataset_name
        self.info = info
        self.plot_prefix = self._get_plot_prefix()
        self.plot_paths = []
    
    def _get_plot_prefix(self) -> str:
        """Get plot filename prefix without extension."""
        plot_prefix = self.dataset_name
        for ext in Config.SUPPORTED_FORMATS:
            if plot_prefix.endswith(ext):
                plot_prefix = plot_prefix[:-len(ext)]
                break
        return plot_prefix
    
    def create_all_visualizations(self) -> List[Path]:
        """Create all visualizations and return their paths."""
        logger.info(f"\n📊 Creating visualizations...")
        
        # Create all visualization types
        visualization_methods = [
            self._create_distributions,
            self._create_missing_values_plot,
            self._create_categorical_plots,
            self._create_box_plots,
            self._create_statistics_summary
        ]
        
        for method in visualization_methods:
            try:
                method()
            except Exception as e:
                logger.error(f"Error in {method.__name__}: {e}")
                continue
        
        return self.plot_paths
    
    def _save_plot(self, filename: str, figsize: Optional[Tuple] = None) -> None:
        """Save plot with consistent settings."""
        if figsize:
            plt.figure(figsize=figsize)
        
        plot_path = PLOTS_DIR / f"{self.plot_prefix}_{filename}.png"
        plt.savefig(plot_path, dpi=Config.DPI, bbox_inches='tight')
        plt.close()
        self.plot_paths.append(plot_path)
        logger.info(f"   ✅ Saved: {self.plot_prefix}_{filename}.png")
    def _create_distributions(self) -> None:
        """Create detailed distribution plots for numeric columns with statistical overlays."""
        if not self.info['numeric_cols']:
            return
            
        n_cols = min(len(self.info['numeric_cols']), Config.MAX_COLUMNS_DIST)
        n_rows = (n_cols + 2) // 3
        
        fig, axes = plt.subplots(n_rows, 3, figsize=(20, 8 * n_rows))
        if n_rows == 1:
            axes = axes.reshape(1, -1)
        
        for i, col in enumerate(self.info['numeric_cols'][:n_cols]):
            row, col_idx = i // 3, i % 3
            ax = axes[row, col_idx]
            
            clean_data = self.df[col].dropna()
            if len(clean_data) == 0:
                ax.text(0.5, 0.5, 'No data available', 
                       transform=ax.transAxes, ha='center', va='center')
                ax.set_title(f'{col} Distribution', fontsize=12, fontweight='bold')
                continue
            
            # Calculate statistics
            mean_val = clean_data.mean()
            median_val = clean_data.median()
            std_val = clean_data.std()
            skewness = clean_data.skew()
            kurtosis = clean_data.kurtosis()
            q1 = clean_data.quantile(0.25)
            q3 = clean_data.quantile(0.75)
            iqr = q3 - q1
            
            # Create histogram with improved bins
            n_bins = min(50, max(10, int(np.sqrt(len(clean_data)))))
            counts, bins, patches = ax.hist(clean_data, bins=n_bins, alpha=0.7, 
                                          color='lightblue', edgecolor='navy', linewidth=0.8)
            
            # Add density curve
            if len(clean_data) > 1 and std_val > 0:
                x_smooth = np.linspace(clean_data.min(), clean_data.max(), 100)
                # Fit normal distribution
                normal_curve = stats.norm.pdf(x_smooth, mean_val, std_val)
                # Scale to match histogram
                normal_curve = normal_curve * len(clean_data) * (bins[1] - bins[0])
                ax.plot(x_smooth, normal_curve, 'red', linewidth=2, 
                       label='Normal fit', alpha=0.8)
            
            # Add vertical lines for statistics
            ax.axvline(mean_val, color='red', linestyle='--', linewidth=2, 
                      label=f'Mean: {mean_val:.2f}', alpha=0.8)
            ax.axvline(median_val, color='green', linestyle='--', linewidth=2, 
                      label=f'Median: {median_val:.2f}', alpha=0.8)
            ax.axvline(q1, color='orange', linestyle=':', linewidth=1.5, 
                      label=f'Q1: {q1:.2f}', alpha=0.7)
            ax.axvline(q3, color='orange', linestyle=':', linewidth=1.5, 
                      label=f'Q3: {q3:.2f}', alpha=0.7)
            
            # Color histogram bars based on quartiles
            for j, (patch, bin_val) in enumerate(zip(patches, bins[:-1])):
                if bin_val < q1:
                    patch.set_facecolor('lightcoral')
                elif bin_val > q3:
                    patch.set_facecolor('lightcoral')
                else:
                    patch.set_facecolor('lightblue')
            
            # Add comprehensive statistics text box
            stats_text = (
                f'n = {len(clean_data):,}\n'
                f'μ = {mean_val:.3f}\n'
                f'σ = {std_val:.3f}\n'
                f'Skew = {skewness:.3f}\n'
                f'Kurt = {kurtosis:.3f}\n'
                f'IQR = {iqr:.3f}\n'
                f'Range = {clean_data.max() - clean_data.min():.3f}'
            )
            
            # Position text box in corner with good contrast
            ax.text(0.02, 0.98, stats_text, transform=ax.transAxes, 
                   verticalalignment='top', fontsize=9, fontfamily='monospace',
                   bbox=dict(boxstyle='round,pad=0.5', facecolor='white', 
                           alpha=0.9, edgecolor='gray'))
            
            # Enhanced title with distribution shape description
            if abs(skewness) > 1:
                skew_desc = "Highly Skewed"
            elif abs(skewness) > 0.5:
                skew_desc = "Moderately Skewed"
            else:
                skew_desc = "Roughly Symmetric"
            
            if skewness > 0:
                skew_desc += " Right"
            elif skewness < 0:
                skew_desc += " Left"
            
            ax.set_title(f'{col} Distribution\n({skew_desc})', 
                        fontsize=12, fontweight='bold')
            ax.set_xlabel(f'{col} (Units)', fontsize=10)
            ax.set_ylabel('Frequency', fontsize=10)
            ax.grid(True, alpha=0.3)
            
            # Add legend with better positioning
            ax.legend(loc='upper right', fontsize=8, framealpha=0.9)
            
            # Improve axis formatting
            ax.tick_params(axis='both', which='major', labelsize=9)
            
            # Add outlier information using Z-Score method only
            if std_val > 0:
                z_scores = np.abs((clean_data - mean_val) / std_val)
                zscore_outliers = clean_data[z_scores > 3]  # 3 standard deviations
                outlier_count = len(zscore_outliers)
            else:
                outlier_count = 0
            
            if outlier_count > 0:
                outlier_text = f'Outliers: {outlier_count} ({outlier_count/len(clean_data)*100:.1f}%)\n(Z-Score > 3σ)'
                ax.text(0.98, 0.02, outlier_text, transform=ax.transAxes, 
                       verticalalignment='bottom', horizontalalignment='right',
                       fontsize=8, style='italic',
                       bbox=dict(boxstyle='round,pad=0.3', facecolor='yellow', 
                               alpha=0.7))
        
        # Hide empty subplots
        for i in range(n_cols, n_rows * 3):
            row, col_idx = i // 3, i % 3
            axes[row, col_idx].set_visible(False)
        
        plt.tight_layout()
        self._save_plot('distributions')
    
    def _create_missing_values_plot(self) -> None:
        """Create missing values visualization."""
        if self.info['missing_values'] == 0:
            return
            
        missing_data = self.df.isnull().sum().sort_values(ascending=False)
        missing_data = missing_data[missing_data > 0]
        
        plt.figure(figsize=Config.FIGURE_SIZE_SMALL)
        bars = plt.bar(range(len(missing_data)), missing_data.values, color='coral')
        plt.title('Missing Values by Column', fontsize=16, fontweight='bold')
        plt.xlabel('Columns')
        plt.ylabel('Missing Count')
        plt.xticks(range(len(missing_data)), missing_data.index, rotation=45, ha='right')
        
        # Add value labels on bars
        for bar, value in zip(bars, missing_data.values):
            plt.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.5,
                    f'{value}', ha='center', va='bottom')
        
        plt.grid(True, alpha=0.3)
        plt.tight_layout()
        self._save_plot('missing')
    
    def _create_categorical_plots(self) -> None:
        """Create categorical data visualization."""
        if not self.info['categorical_cols']:
            return
            
        n_cat_cols = min(len(self.info['categorical_cols']), Config.MAX_COLUMNS_CATEGORICAL)
        if n_cat_cols == 0:
            return
            
        fig, axes = plt.subplots(2, 2, figsize=Config.FIGURE_SIZE_MEDIUM)
        axes = axes.flatten()
        
        for i, col in enumerate(self.info['categorical_cols'][:n_cat_cols]):
            ax = axes[i]
            top_categories = self.df[col].value_counts().head(10)
            
            bars = ax.barh(range(len(top_categories)), top_categories.values, color='lightgreen')
            ax.set_yticks(range(len(top_categories)))
            ax.set_yticklabels(top_categories.index)
            ax.set_xlabel('Count')
            ax.set_title(f'Top Categories: {col}', fontweight='bold')
            
            # Add value labels
            for j, (bar, value) in enumerate(zip(bars, top_categories.values)):
                ax.text(bar.get_width() + 0.1, bar.get_y() + bar.get_height()/2.,
                       f'{value}', ha='left', va='center')
            ax.grid(True, alpha=0.3)
        
        # Hide empty subplots
        for i in range(n_cat_cols, 4):
            axes[i].set_visible(False)
        
        plt.tight_layout()
        self._save_plot('categories')
    
    def _create_box_plots(self) -> None:
        """Create box plots for outlier detection."""
        if not self.info['numeric_cols']:
            return
            
        n_cols = min(len(self.info['numeric_cols']), Config.MAX_COLUMNS_QQ)
        n_rows = (n_cols + 2) // 3
        
        fig, axes = plt.subplots(n_rows, 3, figsize=(18, 6 * n_rows))
        if n_rows == 1:
            axes = axes.reshape(1, -1)
        
        for i, col in enumerate(self.info['numeric_cols'][:n_cols]):
            row, col_idx = i // 3, i % 3
            ax = axes[row, col_idx]
            
            ax.boxplot(self.df[col].dropna(), patch_artist=True, 
                      boxprops=dict(facecolor='lightblue', alpha=0.7),
                      medianprops=dict(color='red', linewidth=2))
            ax.set_title(f'{col} - Box Plot', fontsize=12, fontweight='bold')
            ax.set_ylabel(col)
            ax.grid(True, alpha=0.3)
            
            # Add statistics text
            median_val = self.df[col].median()
            iqr_val = self.df[col].quantile(0.75) - self.df[col].quantile(0.25)
            stats_text = f"Median: {median_val:.2f}\nIQR: {iqr_val:.2f}"
            ax.text(0.02, 0.98, stats_text, transform=ax.transAxes, 
                   verticalalignment='top', 
                   bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.8))
        
        # Hide empty subplots
        for i in range(n_cols, n_rows * 3):
            row, col_idx = i // 3, i % 3
            axes[row, col_idx].set_visible(False)
        
        plt.tight_layout()
        self._save_plot('boxplots')
    
    def _create_statistics_summary(self) -> None:
        """Create comprehensive summary statistics visualization with detailed analysis."""
        if not self.info['numeric_cols']:
            return
            
        # Create a larger figure with 6 subplots for more detailed analysis
        fig = plt.figure(figsize=(24, 16))
        
        # Create a 3x2 grid for comprehensive statistics
        ax1 = plt.subplot(3, 2, 1)  # Central Tendency Comparison
        ax2 = plt.subplot(3, 2, 2)  # Variability Measures
        ax3 = plt.subplot(3, 2, 3)  # Distribution Shape Analysis
        ax4 = plt.subplot(3, 2, 4)  # Outlier Analysis
        ax5 = plt.subplot(3, 2, 5)  # Data Quality Metrics
        ax6 = plt.subplot(3, 2, 6)  # Statistical Tests Summary
        
        # 1. Enhanced Central Tendency Comparison with Mode
        means = self.df[self.info['numeric_cols']].mean()
        medians = self.df[self.info['numeric_cols']].median()
        
        # Calculate mode (most frequent value for each column)
        modes = []
        for col in self.info['numeric_cols']:
            mode_val = self.df[col].mode()
            modes.append(mode_val.iloc[0] if len(mode_val) > 0 else np.nan)
        modes = pd.Series(modes, index=self.info['numeric_cols'])
        
        x_pos = np.arange(len(self.info['numeric_cols']))
        width = 0.25
        
        bars1 = ax1.bar(x_pos - width, means, width, label='Mean', alpha=0.8, color='skyblue', edgecolor='navy')
        bars2 = ax1.bar(x_pos, medians, width, label='Median', alpha=0.8, color='lightcoral', edgecolor='darkred')
        bars3 = ax1.bar(x_pos + width, modes, width, label='Mode', alpha=0.8, color='lightgreen', edgecolor='darkgreen')
        
        # Add value labels on bars
        for bars, values in [(bars1, means), (bars2, medians), (bars3, modes)]:
            for bar, value in zip(bars, values):
                if not np.isnan(value):
                    ax1.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.01 * max(means.max(), medians.max()),
                            f'{value:.2f}', ha='center', va='bottom', fontsize=8, rotation=0)
        
        ax1.set_xlabel('Columns', fontsize=12)
        ax1.set_ylabel('Values', fontsize=12)
        ax1.set_title('Central Tendency Comparison\n(Mean, Median, Mode)', fontweight='bold', fontsize=14)
        ax1.set_xticks(x_pos)
        ax1.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        ax1.legend(loc='upper right')
        ax1.grid(True, alpha=0.3)
        
        # 2. Enhanced Variability Measures
        stds = self.df[self.info['numeric_cols']].std()
        vars = self.df[self.info['numeric_cols']].var()
        ranges = self.df[self.info['numeric_cols']].max() - self.df[self.info['numeric_cols']].min()
        
        # Calculate Coefficient of Variation (CV)
        cvs = (stds / means.abs()) * 100  # Convert to percentage
        
        x_pos2 = np.arange(len(self.info['numeric_cols']))
        width2 = 0.2
        
        # Create secondary y-axis for CV
        ax2_twin = ax2.twinx()
        
        bars1 = ax2.bar(x_pos2 - width2*1.5, stds, width2, label='Std Dev', alpha=0.8, color='orange', edgecolor='darkorange')
        bars2 = ax2.bar(x_pos2 - width2*0.5, ranges, width2, label='Range', alpha=0.8, color='purple', edgecolor='darkviolet')
        bars3 = ax2_twin.bar(x_pos2 + width2*0.5, cvs, width2, label='CV (%)', alpha=0.8, color='red', edgecolor='darkred')
        
        # Add value labels
        for bar, value in zip(bars1, stds):
            ax2.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.01 * stds.max(),
                    f'{value:.2f}', ha='center', va='bottom', fontsize=8)
        
        for bar, value in zip(bars3, cvs):
            if not np.isnan(value):
                ax2_twin.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.01 * cvs.max(),
                            f'{value:.1f}%', ha='center', va='bottom', fontsize=8)
        
        ax2.set_xlabel('Columns', fontsize=12)
        ax2.set_ylabel('Standard Deviation & Range', fontsize=12, color='blue')
        ax2_twin.set_ylabel('Coefficient of Variation (%)', fontsize=12, color='red')
        ax2.set_title('Variability Measures\n(Std Dev, Range, CV)', fontweight='bold', fontsize=14)
        ax2.set_xticks(x_pos2)
        ax2.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        ax2.legend(loc='upper left')
        ax2_twin.legend(loc='upper right')
        ax2.grid(True, alpha=0.3)
        ax2.tick_params(axis='y', labelcolor='blue')
        ax2_twin.tick_params(axis='y', labelcolor='red')
        
        # 3. Enhanced Distribution Shape Analysis
        skewness_values = self.df[self.info['numeric_cols']].skew()
        kurtosis_values = self.df[self.info['numeric_cols']].kurtosis()
        
        # Create dual y-axis for skewness and kurtosis
        ax3_twin = ax3.twinx()
        
        x_pos3 = np.arange(len(self.info['numeric_cols']))
        width3 = 0.35
        
        # Color coding for skewness interpretation
        skew_colors = []
        for s in skewness_values:
            if abs(s) > 1:
                skew_colors.append('red')  # Highly skewed
            elif abs(s) > 0.5:
                skew_colors.append('orange')  # Moderately skewed
            else:
                skew_colors.append('green')  # Roughly symmetric
        
        bars1 = ax3.bar(x_pos3 - width3/2, skewness_values, width3, label='Skewness', 
                       alpha=0.8, color=skew_colors, edgecolor='black')
        bars2 = ax3_twin.bar(x_pos3 + width3/2, kurtosis_values, width3, label='Kurtosis', 
                           alpha=0.8, color='cyan', edgecolor='darkblue')
        
        # Add value labels and interpretation
        for bar, value in zip(bars1, skewness_values):
            interpretation = 'Sym' if abs(value) <= 0.5 else 'Mod' if abs(value) <= 1 else 'High'
            ax3.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.05,
                    f'{value:.2f}\n({interpretation})', ha='center', va='bottom', fontsize=8)
        
        for bar, value in zip(bars2, kurtosis_values):
            kurt_type = 'Platy' if value < -1 else 'Lepto' if value > 1 else 'Meso'
            ax3_twin.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.05,
                         f'{value:.2f}\n({kurt_type})', ha='center', va='bottom', fontsize=8)
        
        ax3.set_xlabel('Columns', fontsize=12)
        ax3.set_ylabel('Skewness', fontsize=12, color='black')
        ax3_twin.set_ylabel('Kurtosis', fontsize=12, color='darkblue')
        ax3.set_title('Distribution Shape Analysis\n(Skewness & Kurtosis)', fontweight='bold', fontsize=14)
        ax3.set_xticks(x_pos3)
        ax3.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        
        # Add reference lines
        ax3.axhline(y=0, color='black', linestyle='-', alpha=0.3)
        ax3.axhline(y=0.5, color='orange', linestyle='--', alpha=0.5, label='Moderate skew')
        ax3.axhline(y=-0.5, color='orange', linestyle='--', alpha=0.5)
        ax3.axhline(y=1, color='red', linestyle='--', alpha=0.5, label='High skew')
        ax3.axhline(y=-1, color='red', linestyle='--', alpha=0.5)
        
        ax3_twin.axhline(y=0, color='darkblue', linestyle='-', alpha=0.3)
        ax3_twin.axhline(y=3, color='darkblue', linestyle=':', alpha=0.5, label='Excess kurtosis')
        ax3_twin.axhline(y=-3, color='darkblue', linestyle=':', alpha=0.5)
        
        ax3.legend(loc='upper left')
        ax3_twin.legend(loc='upper right')
        ax3.grid(True, alpha=0.3)
        ax3.tick_params(axis='y', labelcolor='black')
        ax3_twin.tick_params(axis='y', labelcolor='darkblue')
        
        # 4. Enhanced Outlier Analysis with Multiple Methods
        outlier_counts_zscore = []
        outlier_counts_iqr = []
        outlier_percentages = []
        
        for col in self.info['numeric_cols']:
            clean_data = self.df[col].dropna()
            if len(clean_data) == 0:
                outlier_counts_zscore.append(0)
                outlier_counts_iqr.append(0)
                outlier_percentages.append(0)
                continue
                
            # Z-Score Method (3 standard deviations)
            if clean_data.std() > 0:
                z_scores = np.abs((clean_data - clean_data.mean()) / clean_data.std())
                zscore_outliers = len(clean_data[z_scores > 3])
            else:
                zscore_outliers = 0
                
            # IQR Method
            Q1 = clean_data.quantile(0.25)
            Q3 = clean_data.quantile(0.75)
            IQR = Q3 - Q1
            iqr_outliers = len(clean_data[(clean_data < (Q1 - 1.5 * IQR)) | 
                                        (clean_data > (Q3 + 1.5 * IQR))])
            
            outlier_counts_zscore.append(zscore_outliers)
            outlier_counts_iqr.append(iqr_outliers)
            outlier_percentages.append((zscore_outliers / len(clean_data)) * 100)
        
        x_pos4 = np.arange(len(self.info['numeric_cols']))
        width4 = 0.35
        
        bars1 = ax4.bar(x_pos4 - width4/2, outlier_counts_zscore, width4, 
                       label='Z-Score (3σ)', alpha=0.8, color='purple', edgecolor='darkviolet')
        bars2 = ax4.bar(x_pos4 + width4/2, outlier_counts_iqr, width4, 
                       label='IQR Method', alpha=0.8, color='brown', edgecolor='darkred')
        
        # Add detailed labels with percentages
        for bar, count, pct in zip(bars1, outlier_counts_zscore, outlier_percentages):
            ax4.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.5,
                    f'{count}\n({pct:.1f}%)', ha='center', va='bottom', fontsize=8)
        
        for bar, count, col in zip(bars2, outlier_counts_iqr, self.info['numeric_cols']):
            clean_data = self.df[col].dropna()
            pct_iqr = (count / len(clean_data)) * 100 if len(clean_data) > 0 else 0
            ax4.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.5,
                    f'{count}\n({pct_iqr:.1f}%)', ha='center', va='bottom', fontsize=8)
        
        ax4.set_xlabel('Columns', fontsize=12)
        ax4.set_ylabel('Number of Outliers', fontsize=12)
        ax4.set_title('Outlier Detection Comparison\n(Z-Score vs IQR Methods)', fontweight='bold', fontsize=14)
        ax4.set_xticks(x_pos4)
        ax4.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        ax4.legend()
        ax4.grid(True, alpha=0.3)
        
        # 5. Data Quality Metrics
        completeness_pct = []
        unique_ratios = []
        zero_counts = []
        
        for col in self.info['numeric_cols']:
            # Completeness percentage
            completeness = (1 - self.df[col].isnull().sum() / len(self.df)) * 100
            completeness_pct.append(completeness)
            
            # Unique value ratio
            unique_ratio = (self.df[col].nunique() / len(self.df.dropna(subset=[col]))) * 100
            unique_ratios.append(unique_ratio if not np.isnan(unique_ratio) else 0)
            
            # Zero values count
            zero_count = (self.df[col] == 0).sum()
            zero_counts.append(zero_count)
        
        x_pos5 = np.arange(len(self.info['numeric_cols']))
        width5 = 0.25
        
        # Create secondary y-axis for percentages
        ax5_twin = ax5.twinx()
        
        bars1 = ax5_twin.bar(x_pos5 - width5, completeness_pct, width5, 
                           label='Completeness (%)', alpha=0.8, color='green', edgecolor='darkgreen')
        bars2 = ax5_twin.bar(x_pos5, unique_ratios, width5, 
                           label='Uniqueness (%)', alpha=0.8, color='blue', edgecolor='darkblue')
        bars3 = ax5.bar(x_pos5 + width5, zero_counts, width5, 
                       label='Zero Count', alpha=0.8, color='gray', edgecolor='black')
        
        # Add value labels
        for bar, value in zip(bars1, completeness_pct):
            ax5_twin.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 1,
                         f'{value:.1f}%', ha='center', va='bottom', fontsize=8)
        
        for bar, value in zip(bars3, zero_counts):
            ax5.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.5,
                    f'{value}', ha='center', va='bottom', fontsize=8)
        
        ax5.set_xlabel('Columns', fontsize=12)
        ax5.set_ylabel('Zero Values Count', fontsize=12, color='black')
        ax5_twin.set_ylabel('Percentage (%)', fontsize=12, color='blue')
        ax5.set_title('Data Quality Metrics\n(Completeness, Uniqueness, Zeros)', fontweight='bold', fontsize=14)
        ax5.set_xticks(x_pos5)
        ax5.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        ax5.legend(loc='lower left')
        ax5_twin.legend(loc='upper right')
        ax5.grid(True, alpha=0.3)
        ax5.tick_params(axis='y', labelcolor='black')
        ax5_twin.tick_params(axis='y', labelcolor='blue')
        
        # 6. Statistical Tests Summary
        normality_tests = []
        correlation_strengths = []
        
        for col in self.info['numeric_cols']:
            clean_data = self.df[col].dropna()
            
            # Shapiro-Wilk normality test (for samples <= 5000)
            if len(clean_data) > 3 and len(clean_data) <= 5000:
                try:
                    _, p_value = stats.shapiro(clean_data)
                    normality_tests.append(p_value)
                except:
                    normality_tests.append(0)
            else:
                normality_tests.append(0)
            
            # Maximum correlation with other numeric columns
            max_corr = 0
            for other_col in self.info['numeric_cols']:
                if col != other_col:
                    corr = self.df[[col, other_col]].corr().iloc[0, 1]
                    if not np.isnan(corr):
                        max_corr = max(max_corr, abs(corr))
            correlation_strengths.append(max_corr)
        
        x_pos6 = np.arange(len(self.info['numeric_cols']))
        width6 = 0.35
        
        # Create dual y-axis
        ax6_twin = ax6.twinx()
        
        bars1 = ax6.bar(x_pos6 - width6/2, normality_tests, width6, 
                       label='Normality p-value', alpha=0.8, color='lightblue', edgecolor='darkblue')
        bars2 = ax6_twin.bar(x_pos6 + width6/2, correlation_strengths, width6, 
                           label='Max |Correlation|', alpha=0.8, color='salmon', edgecolor='darkred')
        
        # Add interpretation labels
        for bar, p_val in zip(bars1, normality_tests):
            normal_status = 'Normal' if p_val > 0.05 else 'Non-Normal' if p_val > 0 else 'N/A'
            ax6.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.02,
                    f'{p_val:.3f}\n({normal_status})', ha='center', va='bottom', fontsize=8)
        
        for bar, corr in zip(bars2, correlation_strengths):
            corr_strength = 'Strong' if corr > 0.7 else 'Moderate' if corr > 0.3 else 'Weak'
            ax6_twin.text(bar.get_x() + bar.get_width()/2., bar.get_height() + 0.02,
                         f'{corr:.3f}\n({corr_strength})', ha='center', va='bottom', fontsize=8)
        
        ax6.set_xlabel('Columns', fontsize=12)
        ax6.set_ylabel('Normality Test p-value', fontsize=12, color='darkblue')
        ax6_twin.set_ylabel('Maximum |Correlation|', fontsize=12, color='darkred')
        ax6.set_title('Statistical Tests Summary\n(Normality & Correlation)', fontweight='bold', fontsize=14)
        ax6.set_xticks(x_pos6)
        ax6.set_xticklabels(self.info['numeric_cols'], rotation=45, ha='right')
        
        # Add reference lines
        ax6.axhline(y=0.05, color='red', linestyle='--', alpha=0.7, label='α = 0.05')
        ax6_twin.axhline(y=0.3, color='orange', linestyle='--', alpha=0.7, label='Moderate corr')
        ax6_twin.axhline(y=0.7, color='red', linestyle='--', alpha=0.7, label='Strong corr')
        
        ax6.legend(loc='upper left')
        ax6_twin.legend(loc='upper right')
        ax6.grid(True, alpha=0.3)
        ax6.tick_params(axis='y', labelcolor='darkblue')
        ax6_twin.tick_params(axis='y', labelcolor='darkred')
        
        # Add comprehensive title for the entire figure
        fig.suptitle(f'Comprehensive Statistical Analysis Summary\nDataset: {self.dataset_name}', 
                    fontsize=18, fontweight='bold', y=0.98)
        
        plt.tight_layout()
        plt.subplots_adjust(top=0.93)  # Make room for the main title
        self._save_plot('statistics')


class ReportGenerator:
    """Handles HTML report generation."""
    
    def __init__(self, df: pd.DataFrame, dataset_name: str, info: Dict, plot_paths: List[Path]):
        self.df = df
        self.dataset_name = dataset_name
        self.info = info
        self.plot_paths = plot_paths
    
    def generate_report(self) -> Path:
        """Generate comprehensive HTML report."""
        logger.info(f"\n📄 Generating HTML report...")
        
        report_name = self._get_report_name()
        report_path = REPORTS_DIR / report_name
        
        html_content = self._build_html_content()
        
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write(html_content)
        
        logger.info(f"   ✅ Report saved: {report_name}")
        return report_path
    
    def _get_report_name(self) -> str:
        """Get report filename."""
        report_name = self.dataset_name
        for ext in Config.SUPPORTED_FORMATS:
            if report_name.endswith(ext):
                report_name = report_name[:-len(ext)]
                break
        return f"{report_name}_report.html"
    
    def _image_to_base64(self, image_path: Path) -> str:
        """Convert image to base64 for embedding."""
        if image_path.exists():
            with open(image_path, "rb") as img_file:
                return base64.b64encode(img_file.read()).decode()
        return ""
    
    def _build_html_content(self) -> str:
        """Build complete HTML content."""
        html_parts = [
            self._get_html_header(),
            self._get_dataset_overview(),
            self._get_data_quality_section(),
            self._get_column_details(),
            self._get_statistical_summary(),
            self._get_visualizations_section(),
            self._get_html_footer()
        ]
        return ''.join(html_parts)
    
    def _get_html_header(self) -> str:
        """Get HTML header with styles."""
        return f"""
        <!DOCTYPE html>
        <html lang="en">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Data Analysis Report - {self.dataset_name}</title>
            <style>
                body {{ 
                    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
                    line-height: 1.6; margin: 0; padding: 20px; background-color: #f5f5f5;
                }}
                .container {{ 
                    max-width: 1200px; margin: 0 auto; background: white; padding: 30px; 
                    border-radius: 10px; box-shadow: 0 0 20px rgba(0,0,0,0.1);
                }}
                h1 {{ 
                    color: #2c3e50; text-align: center; margin-bottom: 30px; 
                    border-bottom: 3px solid #3498db; padding-bottom: 10px;
                }}
                h2 {{ 
                    color: #34495e; margin-top: 30px; margin-bottom: 15px; 
                    border-left: 4px solid #3498db; padding-left: 15px;
                }}
                h3 {{ color: #2c3e50; margin-top: 20px; }}
                .summary-box {{ 
                    background: #ecf0f1; padding: 20px; border-radius: 8px; 
                    margin: 20px 0; border-left: 5px solid #3498db;
                }}
                .stats-grid {{ 
                    display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); 
                    gap: 15px; margin: 20px 0;
                }}
                .stat-card {{ 
                    background: #ffffff; padding: 15px; border-radius: 8px; 
                    border: 1px solid #bdc3c7; text-align: center;
                }}
                .stat-number {{ 
                    font-size: 2em; font-weight: bold; color: #e74c3c; display: block;
                }}
                .stat-label {{ color: #7f8c8d; font-size: 0.9em; }}
                table {{ 
                    width: 100%; border-collapse: collapse; margin: 20px 0; background: white;
                }}
                th, td {{ border: 1px solid #bdc3c7; padding: 12px; text-align: left; }}
                th {{ background-color: #3498db; color: white; font-weight: bold; }}
                tr:nth-child(even) {{ background-color: #f8f9fa; }}
                .plot-container {{ 
                    text-align: center; margin: 30px 0; background: white; padding: 20px; 
                    border-radius: 8px; box-shadow: 0 2px 5px rgba(0,0,0,0.1);
                }}
                .plot-container img {{ max-width: 100%; height: auto; border-radius: 5px; }}
                .metadata {{ 
                    background: #f8f9fa; padding: 15px; border-radius: 8px; 
                    font-size: 0.9em; color: #6c757d; margin-top: 30px;
                }}
                .alert {{ padding: 15px; margin: 15px 0; border-radius: 5px; }}
                .alert-warning {{ 
                    background-color: #fff3cd; border: 1px solid #ffeaa7; color: #856404;
                }}
                .alert-success {{ 
                    background-color: #d4edda; border: 1px solid #c3e6cb; color: #155724;
                }}
            </style>
        </head>
        <body>
            <div class="container">
                <h1>📊 Data Analysis Report</h1>
                <div class="summary-box">
                    <h3>Dataset: {self.dataset_name}</h3>
                    <p><strong>Generated:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
                    <p><strong>Analysis Tool:</strong> Data Analyzer v2.0</p>
                </div>
        """

    def _get_dataset_overview(self) -> str:
        """Get dataset overview section."""
        memory_usage = self.df.memory_usage(deep=True).sum() / 1024**2
        return f"""
                <h2>📊 Dataset Overview</h2>
                <div class="stats-grid">
                    <div class="stat-card">
                        <span class="stat-number">{self.df.shape[0]:,}</span>
                        <span class="stat-label">Rows</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-number">{self.df.shape[1]}</span>
                        <span class="stat-label">Columns</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-number">{memory_usage:.2f} MB</span>
                        <span class="stat-label">Memory Usage</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-number">{len(self.info['numeric_cols'])}</span>
                        <span class="stat-label">Numeric Columns</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-number">{len(self.info['categorical_cols'])}</span>
                        <span class="stat-label">Categorical Columns</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-number">{self.info['missing_values']:,}</span>
                        <span class="stat-label">Missing Values</span>
                    </div>
                </div>
        """
    
    def _get_data_quality_section(self) -> str:
        """Get data quality assessment section."""
        html = '<h2>🔍 Data Quality Assessment</h2>'
        
        if self.info['missing_values'] > 0:
            missing_pct = (self.info['missing_values'] / self.df.size) * 100
            html += f'''
                <div class="alert alert-warning">
                    <strong>⚠️ Missing Data Detected:</strong> {self.info['missing_values']:,} missing values 
                    ({missing_pct:.2f}% of total data)
                </div>
            '''
        else:
            html += '''
                <div class="alert alert-success">
                    <strong>✅ No Missing Data:</strong> Dataset is complete with no missing values.
                </div>
            '''
        
        if self.info['duplicates'] > 0:
            dup_pct = (self.info['duplicates'] / len(self.df)) * 100
            html += f'''
                <div class="alert alert-warning">
                    <strong>🔄 Duplicate Rows:</strong> {self.info['duplicates']:,} duplicate rows found 
                    ({dup_pct:.2f}% of total rows)
                </div>
            '''
        else:
            html += '''
                <div class="alert alert-success">
                    <strong>✅ No Duplicates:</strong> All rows are unique.
                </div>
            '''
        
        return html
    
    def _get_column_details(self) -> str:
        """Get column details table."""
        html = '''
                <h2>📋 Column Details</h2>
                <table>
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Column Name</th>
                            <th>Data Type</th>
                            <th>Unique Values</th>
                            <th>Missing</th>
                            <th>Missing %</th>
                            <th>Additional Info</th>
                        </tr>
                    </thead>
                    <tbody>
        '''
        
        for i, col in enumerate(self.df.columns, 1):
            dtype = str(self.df[col].dtype)
            unique_vals = self.df[col].nunique()
            missing_count = self.df[col].isnull().sum()
            missing_pct = (missing_count / len(self.df)) * 100
            
            additional_info = ""
            if col in self.info['numeric_cols'] and self.df[col].dropna().shape[0] > 0:
                min_val = self.df[col].min()
                max_val = self.df[col].max()
                additional_info = f"Range: {min_val:.2f} to {max_val:.2f}"
            elif col in self.info['categorical_cols'] and self.df[col].dropna().shape[0] > 0:
                top_value = self.df[col].mode()[0] if not self.df[col].mode().empty else "N/A"
                additional_info = f"Most frequent: '{top_value}'"
            
            html += f'''
                        <tr>
                            <td>{i}</td>
                            <td><strong>{col}</strong></td>
                            <td>{dtype}</td>
                            <td>{unique_vals:,}</td>
                            <td>{missing_count:,}</td>
                            <td>{missing_pct:.1f}%</td>
                            <td>{additional_info}</td>
                        </tr>
            '''
        
        html += '''
                    </tbody>
                </table>
        '''
        return html
    
    def _get_statistical_summary(self) -> str:
        """Get statistical summary section."""
        if not self.info['numeric_cols']:
            return ""
            
        html = '''
                <h2>📊 Statistical Summary (Numeric Columns)</h2>
                <table>
                    <thead>
                        <tr>
                            <th>Column</th>
                            <th>Count</th>
                            <th>Mean</th>
                            <th>Std</th>
                            <th>Min</th>
                            <th>25%</th>
                            <th>50%</th>
                            <th>75%</th>
                            <th>Max</th>
                            <th>Skewness</th>
                        </tr>
                    </thead>
                    <tbody>
        '''
        
        desc = self.df[self.info['numeric_cols']].describe()
        for col in self.info['numeric_cols']:
            if col in desc.columns:
                skewness = self.df[col].dropna().skew() if len(self.df[col].dropna()) > 1 else 0
                html += f'''
                        <tr>
                            <td><strong>{col}</strong></td>
                            <td>{desc.loc['count', col]:.0f}</td>
                            <td>{desc.loc['mean', col]:.3f}</td>
                            <td>{desc.loc['std', col]:.3f}</td>
                            <td>{desc.loc['min', col]:.3f}</td>
                            <td>{desc.loc['25%', col]:.3f}</td>
                            <td>{desc.loc['50%', col]:.3f}</td>
                            <td>{desc.loc['75%', col]:.3f}</td>
                            <td>{desc.loc['max', col]:.3f}</td>
                            <td>{skewness:.3f}</td>
                        </tr>
                '''
        
        html += '''
                    </tbody>
                </table>
        '''
        return html
    
    def _get_visualizations_section(self) -> str:
        """Get visualizations section."""
        html = '<h2>📈 Data Visualizations</h2>'
        
        for plot_path in self.plot_paths:
            if plot_path.exists():
                plot_filename = plot_path.stem
                dataset_prefix = self.dataset_name
                for ext in Config.SUPPORTED_FORMATS:
                    if dataset_prefix.endswith(ext):
                        dataset_prefix = dataset_prefix[:-len(ext)]
                        break
                
                plot_name = plot_filename.replace(dataset_prefix + '_', '').replace('_', ' ').title()
                image_b64 = self._image_to_base64(plot_path)
                if image_b64:
                    html += f'''
                <div class="plot-container">
                    <h3>{plot_name}</h3>
                    <img src="data:image/png;base64,{image_b64}" alt="{plot_name}">
                </div>
                    '''
        return html
    
    def _get_html_footer(self) -> str:
        """Get HTML footer."""
        return f'''
                <div class="metadata">
                    <p><strong>Report generated by:</strong> Data Analysis Tool v2.0</p>
                    <p><strong>Timestamp:</strong> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
                    <p><strong>Dataset:</strong> {self.dataset_name}</p>
                    <p><strong>Total analysis time:</strong> Complete</p>
                </div>
            </div>
        </body>
        </html>
        '''


class DataAnalysisApp:
    """Main application class that coordinates all components."""
    
    def __init__(self):
        self.available_datasets = self._get_available_datasets()
    
    def _get_available_datasets(self) -> List[Path]:
        """Get list of available datasets."""
        datasets = []
        for ext in Config.SUPPORTED_FORMATS:
            datasets.extend(DATA_DIR.glob(f"*{ext}"))
        return datasets
    
    def analyze_dataset(self, dataset_name: str) -> Optional[Path]:
        """Analyze a specific dataset."""
        dataset_path = self._find_dataset(dataset_name)
        if not dataset_path:
            self._show_available_datasets()
            return None
        
        # Load dataset
        df = DataLoader.load_dataset(dataset_path)
        if df is None:
            return None
        
        # Analyze dataset
        analyzer = DataAnalyzer(df, dataset_path.name)
        info = analyzer.analyze_dataset()
        
        # Create visualizations
        viz_engine = VisualizationEngine(df, dataset_path.name, info)
        plot_paths = viz_engine.create_all_visualizations()
        
        # Generate report
        report_gen = ReportGenerator(df, dataset_path.name, info, plot_paths)
        report_path = report_gen.generate_report()
        
        logger.info(f"\n🎉 Analysis complete!")
        logger.info(f"📄 Report generated: {report_path}")
        logger.info(f"📊 Visualizations saved in: {PLOTS_DIR}")
        
        return report_path
    
    def analyze_first_dataset(self) -> Optional[Path]:
        """Analyze the first available dataset."""
        if not self.available_datasets:
            logger.error("❌ No datasets found in data directory!")
            logger.info("   Supported formats: .csv, .xlsx, .xls")
            return None
        
        logger.info("📊 Data Analysis Tool")
        logger.info("=" * 50)
        
        logger.info(f"📁 Found {len(self.available_datasets)} datasets:")
        for i, dataset in enumerate(self.available_datasets, 1):
            file_size = dataset.stat().st_size / 1024
            file_type = dataset.suffix.upper()
            logger.info(f"   {i:2d}. {dataset.name} ({file_size:.1f} KB) [{file_type}]")
        
        # Process first dataset
        dataset_path = self.available_datasets[0]
        return self.analyze_dataset(dataset_path.name)
    
    def _find_dataset(self, dataset_name: str) -> Optional[Path]:
        """Find dataset by name."""
        possible_paths = [
            DATA_DIR / dataset_name,
            DATA_DIR / f"{dataset_name}.csv",
            DATA_DIR / f"{dataset_name}.xlsx",
            DATA_DIR / f"{dataset_name}.xls"
        ]
        
        for path in possible_paths:
            if path.exists():
                return path
        
        logger.error(f"❌ Dataset not found: {dataset_name}")
        return None
    
    def _show_available_datasets(self):
        """Show available datasets."""
        logger.info(f"\n📁 Available datasets:")
        for i, dataset in enumerate(self.available_datasets, 1):
            file_size = dataset.stat().st_size / 1024
            file_type = dataset.suffix.upper()
            logger.info(f"   {i:2d}. {dataset.name} ({file_size:.1f} KB) [{file_type}]")


# Backward compatibility functions
def load_dataset(file_path: Path) -> Optional[pd.DataFrame]:
    """Backward compatibility wrapper."""
    return DataLoader.load_dataset(file_path)

def analyze_dataset(df: pd.DataFrame, dataset_name: str) -> Dict:
    """Backward compatibility wrapper."""
    analyzer = DataAnalyzer(df, dataset_name)
    return analyzer.analyze_dataset()

def create_visualizations(df: pd.DataFrame, dataset_name: str, info: Dict) -> List[Path]:
    """Backward compatibility wrapper."""
    viz_engine = VisualizationEngine(df, dataset_name, info)
    return viz_engine.create_all_visualizations()

def generate_analysis_report(df: pd.DataFrame, dataset_name: str, info: Dict, plot_paths: List[Path]) -> Path:
    """Backward compatibility wrapper."""
    report_gen = ReportGenerator(df, dataset_name, info, plot_paths)
    return report_gen.generate_report()

def main():
    """Main function - analyze first available dataset."""
    app = DataAnalysisApp()
    report_path = app.analyze_first_dataset()
    if report_path:
        logger.info(f"\n✅ Check {PLOTS_DIR} for visualizations and {REPORTS_DIR} for reports.")

def analyze_specific_dataset(dataset_name: str) -> Optional[Path]:
    """Analyze a specific dataset by name."""
    app = DataAnalysisApp()
    return app.analyze_dataset(dataset_name)


if __name__ == '__main__':
    if len(sys.argv) > 1:
        dataset_name = sys.argv[1]
        analyze_specific_dataset(dataset_name)
    else:
        main()
