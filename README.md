# ExcelIQ | Automated Excel & CSV Analytics Platform

**Transform raw spreadsheet data into meaningful analysis, data-quality insights, and interactive visualizations.**

[GitHub Repository](https://github.com/Yogesh0806/ExcelIQ) · [Report an Issue](https://github.com/Yogesh0806/ExcelIQ/issues) · [LinkedIn](https://www.linkedin.com/in/yogesh-yadav-b0b457330/)

![Excel](https://img.shields.io/badge/Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Business Intelligence](https://img.shields.io/badge/Business%20Intelligence-1E3A8A?style=for-the-badge)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)
![NumPy](https://img.shields.io/badge/NumPy-013243?style=for-the-badge&logo=numpy&logoColor=white)
![SciPy](https://img.shields.io/badge/SciPy-8CAAE6?style=for-the-badge&logo=scipy&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-3F4F75?style=for-the-badge&logo=plotly&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/OpenPyXL-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Git](https://img.shields.io/badge/Git-F05032?style=for-the-badge&logo=git&logoColor=white)
![GitHub](https://img.shields.io/badge/GitHub-181717?style=for-the-badge&logo=github&logoColor=white)

---

## 1. Project Overview

**ExcelIQ** is a Python-based spreadsheet analytics platform built to simplify data ingestion, data-quality assessment, data cleaning, statistical analysis, and interactive visualization.

Developed using Streamlit, Pandas, NumPy, SciPy, and Plotly, ExcelIQ provides a unified environment for converting raw Excel and CSV datasets into structured, analysis-ready information.

Instead of performing repetitive spreadsheet operations manually or switching between multiple tools, users can upload their datasets, inspect data quality, clean inconsistencies, perform exploratory analysis, build interactive dashboards, generate analytical observations, and export processed data.

### Project Objectives

- Simplify and streamline spreadsheet analytics workflows.
- Automate common data-quality assessment tasks.
- Provide interactive data-cleaning and preprocessing capabilities.
- Perform statistical and exploratory data analysis.
- Build configurable and interactive visualizations.
- Generate rule-based insights from actual dataset values.
- Export original and processed datasets in commonly used formats.

---

## 2. Application Preview

ExcelIQ provides a multi-section interface covering the complete spreadsheet analytics workflow.

### Home

The starting point of the application, providing workflow guidance, supported file formats, and information about the currently loaded dataset.

![ExcelIQ Home Page](Images/home_page.png)

### Data Overview

Explore dataset dimensions, column information, data types, missing values, duplicate records, and data-quality summaries.

![ExcelIQ Data Overview](Images/demo_dataOverview.png)

### Data Cleaning

Apply configurable cleaning operations, handle missing values, remove duplicates, standardize column names, and convert data types while retaining the original dataset.

![ExcelIQ Data Cleaning](Images/Demo_cleaning.png)

### Analytics

Perform descriptive statistical analysis, inspect numerical and categorical columns, analyze correlations, and detect potential outliers.

![ExcelIQ Analytics](Images/Demo%20Analytics.png)

### Interactive Dashboard

Create configurable charts, select data fields and aggregation methods, and arrange visualizations in a flexible dashboard layout.

![ExcelIQ Dashboard](Images/Demo_Dashboard.png)

### Automated Insights

Explore dataset-level observations and data-quality findings generated through predefined analytical and statistical rules.

![ExcelIQ Insights](Images/Demo_Insights.png)

---

## 3. Core Features

### 3.1 Data Ingestion & Dataset Exploration

- Upload CSV and Excel datasets.
- Support for `.csv`, `.xlsx`, and `.xls` file formats.
- Multi-worksheet Excel workbook support.
- Interactive worksheet selection.
- Configurable dataset preview.
- Dataset dimensions and column inspection.
- Automatic column-type classification.
- CSV encoding support and delimiter detection.
- File validation and error handling.
- Configurable upload-size restrictions.

### 3.2 Data Profiling & Quality Assessment

Analyze the structure and quality of uploaded datasets.

- Dataset row and column counts.
- Numeric, categorical, text, date/time, and Boolean column classification.
- Missing-value identification and percentage calculation.
- Duplicate-record detection.
- Unique-value and cardinality analysis.
- Completely empty row and column identification.
- Column-level data summaries.
- Dataset-quality indicators.

### 3.3 Data Cleaning & Preprocessing

ExcelIQ provides configurable preprocessing operations to prepare datasets for further analysis.

**Available operations:**

- Handle missing numerical values using mean, median, mode, or zero.
- Handle missing categorical and text values using mode or a custom value.
- Remove rows containing selected missing values.
- Remove completely empty rows and columns.
- Detect and remove duplicate records.
- Trim unnecessary whitespace.
- Standardize column names.
- Convert selected columns into numeric, date/time, text, category, or Boolean types.
- Review cleaning operations through an execution summary.

**Original Data Preservation**

The uploaded dataset is maintained separately from the cleaned working dataset. Cleaning operations are applied to a copy, allowing users to compare the original and cleaned data and reset the working dataset when required.

### 3.4 Statistical Analysis & Exploratory Data Analysis

Explore numerical, categorical, and date-based information through statistical summaries and visual analysis.

**Descriptive Statistics**

- Count
- Mean and median
- Standard deviation
- Minimum and maximum
- Quartiles and percentiles
- Range
- Skewness and kurtosis

**Categorical Analysis**

- Frequency distribution.
- Unique-value counts.
- Most frequent values.
- Percentage distribution.
- Top-category analysis.

**Correlation Analysis**

- Pearson correlation.
- Spearman rank correlation.
- Kendall rank correlation.
- Correlation matrix and heatmap.
- Identification of strong and weak correlation pairs.

**Outlier Detection**

- Interquartile Range (IQR) method.
- Z-score method.
- Configurable detection thresholds.
- Outlier counts and distribution analysis.

**Additional Analysis**

- Numerical distribution analysis.
- Histogram and box-plot analysis.
- Date-range and time-based exploration.
- Shapiro-Wilk normality testing where applicable.

### 3.5 Interactive Dashboard & Data Visualization

ExcelIQ uses Plotly to create interactive charts from uploaded datasets.

**Supported Chart Types**

- Bar Chart
- Line Chart
- Scatter Plot
- Histogram
- Box Plot
- Pie Chart
- Area Chart
- Heatmap

**Dashboard Capabilities**

- Add multiple charts.
- Remove individual charts.
- Clear the complete dashboard.
- Configure chart types and data fields.
- Select aggregation methods such as Sum, Mean, Median, Count, Min, and Max.
- Configure chart grouping and sorting.
- Apply date-based grouping for time-series visualizations.
- Generate suggested charts based on dataset characteristics.
- Choose one-chart or two-chart row layouts.

### 3.6 Automated Analytical Insights

ExcelIQ includes a rule-based analytical insights engine that evaluates uploaded data and generates observations.

It identifies:

- Dataset structure and dimensions.
- Missing-value patterns.
- Duplicate records.
- Empty rows and columns.
- Potential data-quality problems.
- Constant and identifier-like columns.
- Numerical characteristics and unusual patterns.
- Relevant dataset-level observations.

Insights are generated using predefined statistical and analytical rules applied to actual dataset values.

**Important:** The insights engine is rule-based. It does not use generative AI, external LLM APIs, or AI-generated explanations.

### 3.7 Data Export & Reporting

Export original or cleaned datasets in supported formats.

**CSV Export**

- CSV file generation.
- Configurable text encoding.
- Configurable delimiters.
- Custom output filenames.

**Excel Export**

- Excel workbook generation.
- Custom worksheet names.
- Optional column-summary worksheet.
- Custom output filenames.

Users can preview the selected dataset and prepare the export before downloading the generated file.

---

## 4. Application Workflow

ExcelIQ follows a structured workflow from data ingestion to final export.

```text
             Excel / CSV Dataset
                      |
                      v
              File Upload
                      |
                      v
           Validation & Ingestion
                      |
                      v
             Data Overview
                      |
                      v
         Data Profiling & Quality
                      |
                      v
          Data Cleaning & Processing
                      |
                      v
         Statistical Analysis & EDA
                      |
                      v
          Interactive Dashboard
                      |
                      v
             Automated Insights
                      |
                      v
             Data Export
                /         \
               v           v
             CSV         Excel
```

---

## 5. Technology Stack

### Core Technologies

| Technology | Purpose |
|---|---|
| Python 3.13 | Application development and processing |
| Streamlit | Interactive web application interface |
| Pandas | Data manipulation and analysis |
| NumPy | Numerical computation |
| SciPy | Statistical analysis |
| Plotly | Interactive data visualization |
| OpenPyXL | Excel workbook reading and writing |
| xlrd | Legacy `.xls` file reading |
| XlsxWriter | Excel workbook generation |

### Development & Testing

| Technology | Purpose |
|---|---|
| Git | Version control |
| GitHub | Source code management |
| pytest | Python testing framework |

The current `requirements.txt` also includes Statsmodels, Scikit-learn, SQLAlchemy, and ReportLab. These are additional listed dependencies and are not presented as implemented application features.

---

## 6. Project Structure

```text
ExcelIQ/
│
├── Images/
│   ├── home_page.png
│   ├── demo_dataOverview.png
│   ├── Demo_cleaning.png
│   ├── Demo Analytics.png
│   ├── Demo_Dashboard.png
│   └── Demo_Insights.png
│
├── app.py
│   └── Main Streamlit application
│       Data processing, cleaning, analytics,
│       visualization, insights and export
│
├── config.py
│   └── Centralized application configuration,
│       file settings and analysis parameters
│
├── requirements.txt
│   └── Python dependencies
│
├── .gitignore
│   └── Excluded environments, temporary files,
│       private datasets and generated files
│
└── README.md
    └── Project documentation
```

---

## 7. Installation & Execution

### Prerequisites

- Python 3.13
- Git
- pip
- Windows, macOS, or Linux

### Step 1: Clone the Repository

```bash
git clone https://github.com/Yogesh0806/ExcelIQ.git
```

### Step 2: Navigate to the Project Directory

```bash
cd ExcelIQ
```

### Step 3: Create a Virtual Environment

**Windows PowerShell**

```powershell
python -m venv venv
```

**macOS / Linux**

```bash
python3 -m venv venv
```

### Step 4: Activate the Virtual Environment

**Windows PowerShell**

```powershell
.\venv\Scripts\Activate.ps1
```

**macOS / Linux**

```bash
source venv/bin/activate
```

### Step 5: Install Dependencies

```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### Step 6: Run the Application

```bash
streamlit run app.py
```

The application will open in your default browser.

Local application URL:

```text
http://localhost:8501
```

---

## 8. Data Processing & Privacy

ExcelIQ processes uploaded datasets within the environment where the Streamlit application is running.

Key considerations:

- No external AI or LLM API is required.
- Data analysis is performed using Python libraries.
- Original and cleaned datasets are maintained separately during the application session.
- Export operations are initiated by the user.
- The application does not provide persistent database-backed dataset history.
- Users should avoid uploading confidential or personally identifiable information to unsecured deployments.

When deployed on a hosted server, uploaded data is processed in that server's application environment rather than on the user's local computer.

---

## 9. Performance & Design Considerations

The application incorporates several practical design considerations:

- Configurable upload-size limits.
- Configurable dataset preview limits.
- Controlled chart category counts.
- Sampling limits for large scatter plots.
- Sampling for selected statistical and visualization operations.
- Cached analytical calculations during Streamlit reruns.
- Session-state management for dataset and workspace handling.
- Input validation and error handling.
- Reusable data-processing and visualization functions.

These measures are intended to maintain application responsiveness across different dataset sizes.

---

## 10. Future Development Scope

Potential future enhancements include:

- Automated unit and integration testing.
- Advanced data-validation rules.
- Expanded data-profiling capabilities.
- Additional visualization options.
- Advanced anomaly detection.
- Time-series forecasting.
- Extended statistical modelling.
- Persistent analysis history.
- Additional reporting and export formats.
- Performance benchmarking and optimization.

These are potential enhancements and are not represented as currently implemented features.

---

## 11. Project Status

**Status: Core Application Implemented**

ExcelIQ brings spreadsheet ingestion, data-quality assessment, preprocessing, statistical analysis, interactive dashboards, rule-based insights, and data export together in one application.

The project is structured to support further improvements in testing, performance, and analytical capabilities.

---

## 12. Author

**Yogesh Yadav**

Data Science Undergraduate | Data Analytics & Python | Power BI Analyst

- **GitHub:** [@Yogesh0806](https://github.com/Yogesh0806)
- **LinkedIn:** [Yogesh Yadav](https://www.linkedin.com/in/yogesh-yadav-b0b457330/)
- **Project:** [ExcelIQ Repository](https://github.com/Yogesh0806/ExcelIQ)

---

## 13. License

No open-source license has currently been added to this repository. All rights are reserved by default.

---

**ExcelIQ**

*Turning spreadsheet data into structured, actionable insights.*
