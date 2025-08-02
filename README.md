# 📊 Data Analysis Tool

A comprehensive Python tool for automated data exploration and analysis with professional reporting capabilities.

## ✨ Features

### 🔍 **Comprehensive Data Analysis**
- **Automatic data type detection** (numeric, categorical, datetime)
- **Missing values analysis** with detailed statistics
- **Duplicate detection** and reporting
- **Statistical summaries** with descriptive statistics
- **Outlier detection** using Z-Score method
- **Data quality assessment** metrics

### 📈 **Rich Visualizations**
- **Distribution plots** with statistical overlays and normal curve fitting
- **Missing values visualization** with clear bar charts
- **Categorical data exploration** showing top categories
- **Box plots** for outlier detection and quartile analysis
- **Comprehensive statistics summary** with 6-panel detailed analysis:
  - Central tendency comparison (Mean, Median, Mode)
  - Variability measures (Std Dev, Range, CV)
  - Distribution shape analysis (Skewness & Kurtosis)
  - Multi-method outlier detection (Z-Score vs IQR)
  - Data quality metrics (Completeness, Uniqueness, Zeros)
  - Statistical tests (Normality & Correlation analysis)

### 📄 **Professional Reporting**
- **HTML reports** with embedded visualizations
- **Responsive design** with professional styling
- **Comprehensive data summaries** and insights
- **Base64 embedded images** for self-contained reports

### 🗂️ **File Format Support**
- **CSV files** (.csv)
- **Excel files** (.xlsx, .xls)
- **Automatic format detection**
- **Error handling** with helpful messages

## 🚀 Quick Start

### Installation

1. **Clone or download** the project
2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

### Basic Usage

1. **Place your data files** in the `data/` directory
2. **Run the analyzer**:
   ```bash
   python data_analyzer.py
   ```

The tool will automatically:
- Detect and analyze the first dataset found
- Generate comprehensive visualizations
- Create an HTML report
- Save everything in the `results/` directory

### Advanced Usage

**Analyze a specific dataset:**
```python
from data_analyzer import analyze_specific_dataset

# Analyze a specific file
report_path = analyze_specific_dataset("your_data.csv")
print(f"Report saved: {report_path}")
```

**Use individual components:**
```python
from data_analyzer import DataLoader, DataAnalyzer, VisualizationEngine

# Load data
df = DataLoader.load_dataset(Path("data/your_file.csv"))

# Analyze
analyzer = DataAnalyzer(df, "your_file.csv")
info = analyzer.analyze_dataset()

# Create visualizations
viz_engine = VisualizationEngine(df, "your_file.csv", info)
plots = viz_engine.create_all_visualizations()
```

## 📊 Generated Visualizations

### 1. **Distribution Analysis**
- Histograms with statistical overlays
- Normal curve fitting and comparison
- Quartile-based color coding
- Comprehensive statistics boxes
- Outlier identification

### 2. **Missing Values Plot**
- Clear bar chart showing missing data by column
- Percentage and count labels
- Sorted by missing count

### 3. **Categorical Analysis**
- Horizontal bar charts for top categories
- Value counts and labels
- Up to 4 categorical columns

### 4. **Box Plots**
- Outlier detection visualization
- Median and IQR statistics
- Professional styling with statistics boxes

### 5. **Comprehensive Statistics Summary** (6-Panel Analysis)
- **Panel 1**: Central Tendency (Mean, Median, Mode)
- **Panel 2**: Variability Measures (Std Dev, Range, CV%)
- **Panel 3**: Distribution Shape (Skewness & Kurtosis)
- **Panel 4**: Outlier Detection (Z-Score vs IQR methods)
- **Panel 5**: Data Quality (Completeness, Uniqueness, Zeros)
- **Panel 6**: Statistical Tests (Normality & Correlation)

## 📁 Project Structure

```
data-analyzer/
├── data_analyzer.py          # Main analysis tool
├── requirements.txt          # Python dependencies
├── README.md                # This file
├── .gitignore               # Git ignore rules
├── data/                    # Input data directory
│   ├── challenger.csv       # Sample datasets
│   ├── diabetes.csv
│   ├── concrete.csv
│   └── ...
└── results/                 # Output directory
    ├── reports/            # HTML reports
    ├── visualizations/     # PNG plots
    ├── exports/           # Data exports
    └── cache/             # Temporary files
```

## 🔧 Configuration

### Supported File Formats
- CSV files (`.csv`)
- Excel files (`.xlsx`, `.xls`)

### Visualization Limits
- **Distribution plots**: Up to 9 columns
- **Box plots**: Up to 6 columns  
- **Categorical plots**: Up to 4 columns
- **High-resolution output**: 300 DPI

### Statistical Methods
- **Outlier detection**: Z-Score method (3 standard deviations)
- **Normality testing**: Shapiro-Wilk test (≤5000 samples)
- **Distribution fitting**: Normal distribution overlay
- **Missing data**: Comprehensive analysis and visualization

## 📋 Requirements

- **Python 3.8+**
- **pandas** >= 2.0.0 (Data manipulation)
- **numpy** >= 1.24.0 (Numerical computing)
- **matplotlib** >= 3.7.0 (Plotting)
- **seaborn** >= 0.12.0 (Statistical visualization)
- **scipy** >= 1.10.0 (Statistical functions)
- **openpyxl** >= 3.1.0 (Excel file support)
- **xlrd** >= 2.0.0 (Excel file reading)

## 🎯 Use Cases

### **Data Scientists & Analysts**
- Quick exploratory data analysis
- Data quality assessment
- Statistical profiling
- Professional reporting

### **Business Analysts**
- Dataset overview generation
- Missing data identification
- Outlier detection
- Stakeholder reporting

### **Students & Researchers**
- Learning data analysis concepts
- Statistical method comparison
- Academic project reporting
- Data preprocessing insights

### **Data Engineers**
- Data pipeline validation
- Quality monitoring
- Schema analysis
- Documentation generation

## 💡 Tips & Best Practices

### **Data Preparation**
- Ensure column names are descriptive
- Remove or handle special characters in column names
- Consider data types (numeric vs categorical)

### **Performance**
- For large datasets (>100k rows), consider sampling
- Monitor memory usage with large Excel files
- Use CSV format for better performance

### **Interpretation**
- Review outlier detection results carefully
- Consider domain knowledge when interpreting skewness
- Use correlation analysis to identify relationships

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests if applicable
5. Submit a pull request

## 📄 License

This project is open source and available under the MIT License.

## 🆘 Support

For issues, questions, or feature requests:
1. Check the existing documentation
2. Review the sample datasets for examples
3. Create an issue with detailed information

## 🔄 Version History

- **v2.0** - Enhanced statistics visualization, Z-Score outlier detection
- **v1.5** - Added comprehensive statistical analysis
- **v1.0** - Initial release with basic analysis capabilities

---

**Made with ❤️ for data analysis and exploration**
