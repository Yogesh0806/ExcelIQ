# ExcelIQ | Automated Excel & CSV Analytics Platform

\<p align="center">   \<img src="[https://img.shields.io/badge/Python-3.13-3776AB?style=for-the-badge&logo=python&logoColor=white](https://img.shields.io/badge/Python-3.13-3776AB?style=for-the-badge\&logo=python\&logoColor=white)" alt="Python" />   \<img src="[https://img.shields.io/badge/Streamlit-Application-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white](https://img.shields.io/badge/Streamlit-Application-FF4B4B?style=for-the-badge\&logo=streamlit\&logoColor=white)" alt="Streamlit" />   \<img src="[https://img.shields.io/badge/Pandas-Data%20Analysis-150458?style=for-the-badge&logo=pandas&logoColor=white](https://img.shields.io/badge/Pandas-Data%20Analysis-150458?style=for-the-badge\&logo=pandas\&logoColor=white)" alt="Pandas" />   \<img src="[https://img.shields.io/badge/NumPy-Numerical%20Computing-013243?style=for-the-badge&logo=numpy&logoColor=white](https://img.shields.io/badge/NumPy-Numerical%20Computing-013243?style=for-the-badge\&logo=numpy\&logoColor=white)" alt="NumPy" />   \<img src="[https://img.shields.io/badge/Plotly-Visualization-3F4F75?style=for-the-badge&logo=plotly&logoColor=white](https://img.shields.io/badge/Plotly-Visualization-3F4F75?style=for-the-badge\&logo=plotly\&logoColor=white)" alt="Plotly" /> \</p>

\<p align="center">   \<strong>From raw spreadsheet data to meaningful analysis and interactive visualizations.\</strong> \</p>

\<p align="center">
&#x20; \<a href="[https://github.com/Yogesh0806/ExcelIQ](https://github.com/Yogesh0806/ExcelIQ)">GitHub Repository\</a> •
&#x20; \<a href="[https://github.com/Yogesh0806/ExcelIQ/issues](https://github.com/Yogesh0806/ExcelIQ/issues)">Report an Issue\</a> •
&#x20; \<a href="[https://www.linkedin.com/in/yogesh-yadav-b0b457330/](https://www.linkedin.com/in/yogesh-yadav-b0b457330/)">LinkedIn\</a>
\</p>

---

## 1. Project Overview

**ExcelIQ** is a Python-based spreadsheet analytics application developed to streamline the process of data ingestion, data quality assessment, data cleaning, statistical analysis, and interactive visualization.

Built using Streamlit, Pandas, NumPy, and Plotly, the platform provides a unified interface for transforming raw Excel and CSV datasets into structured, analysis-ready information.

Traditional spreadsheet analysis often involves repetitive manual operations, disconnected tools, and time-consuming reporting workflows. ExcelIQ addresses these challenges by integrating essential analytical operations into a single application.

Users can upload datasets, examine their structure, identify data-quality issues, apply cleaning operations, explore statistical patterns, construct interactive dashboards, and export processed datasets.

### Project Objectives

- Automate common spreadsheet data-analysis workflows.
- Simplify data-quality inspection and preprocessing.
- Provide accessible statistical analysis without writing SQL or Python queries.
- Generate interactive, configurable data visualizations.
- Produce rule-based analytical observations from actual dataset values.
- Reduce repetitive manual spreadsheet operations.

## 2. Core Features

### 2.1 Data Ingestion & Dataset Exploration

- Import CSV and Excel workbooks.
- Support for `.csv`, `.xlsx`, and `.xls` formats.
- Read Excel workbooks containing multiple worksheets.
- Select individual worksheets for analysis.
- Display dataset previews with configurable row limits.
- Identify dataset dimensions, column names, and data types.
- Inspect missing values and duplicate records.
- Handle unsupported, empty, and oversized uploads.

### 2.2 Data Profiling & Quality Assessment

- Dataset-level structural analysis.
- Numerical, categorical, text, date/time, and Boolean column classification.
- Column-level missing-value assessment.
- Duplicate-record identification.
- Unique-value and cardinality analysis.
- Data-quality indicators and summary metrics.
- Identification of potential data inconsistencies.

### 2.3 Data Cleaning & Preprocessing

ExcelIQ provides an interactive data-cleaning workflow for preparing datasets for further analysis.

Key operations include:

- Missing-value handling using configurable strategies.
- Duplicate-record removal.
- Column-name standardization.
- Whitespace normalization.
- Data-type inspection and conversion.
- Review of potential outliers.
- Cleaning-operation summaries.

The original uploaded dataset is maintained separately from the cleaned working dataset, allowing users to compare and select the appropriate data source.

### 2.4 Statistical & Exploratory Data Analysis

The analytics section provides statistical summaries and exploratory analysis capabilities.

**Descriptive statistics**

- Mean
- Median
- Standard deviation
- Minimum and maximum
- Quartiles and percentiles
- Distribution summaries

**Column analysis**

- Numerical-column analysis.
- Categorical-value frequency analysis.
- Column-level statistical summaries.

**Correlation analysis**

- Pearson correlation.
- Spearman rank correlation.
- Kendall rank correlation.

**Outlier analysis**

- Interquartile Range (IQR) method.
- Z-score method.
- Configurable detection thresholds.
- Outlier distribution and inspection.

### 2.5 Interactive Dashboard & Visualization

ExcelIQ uses Plotly to create interactive visualizations based on uploaded datasets.

Supported visualization types include:

- Bar charts
- Line charts
- Scatter plots
- Histograms
- Box plots
- Pie charts
- Area charts
- Heatmaps

Dashboard capabilities include:

- Add and remove charts.
- Configure chart dimensions and data fields.
- Select aggregation methods.
- Customize dashboard layout.
- Generate suggested charts based on dataset characteristics.
- Explore data through interactive Plotly visualizations.

### 2.6 Automated Analytical Insights

ExcelIQ includes a rule-based insights engine that evaluates dataset characteristics and generates observations.

It identifies:

- Potential data-quality problems.
- Missing-value patterns.
- Duplicate-record observations.
- Statistical characteristics.
- Unusual numerical patterns.
- Relevant dataset-level findings.

Insights are generated through predefined statistical and analytical rules applied to actual uploaded data. The application does not depend on generative AI or external language-model APIs.

### 2.7 Data Export & Reporting

Users can prepare and download processed datasets in supported formats.

- CSV export.
- Excel workbook export.
- Original and cleaned dataset selection.
- Configurable CSV encoding.
- Configurable CSV delimiters.
- Custom Excel worksheet names.
- Optional column-summary worksheet in Excel exports.
- Export previews and file preparation feedback.

## 3. Application Workflow

```text
       Excel / CSV Dataset
               |
               v
       File Upload & Validation
               |
               v
       Dataset Ingestion
               |
               v
       Data Preview & Profiling
               |
               v
       Data Quality Assessment
               |
               v
       Data Cleaning & Preprocessing
               |
               v
       Statistical Analysis & EDA
               |
               v
       Interactive Dashboard
               |
               v
       Rule-Based Insights
               |
               v
       CSV / Excel Export
```

## 4. Technology Stack

### Primary Technologies

\<p>
&#x20; \<img src="[https://skillicons.dev/icons?i=python](https://skillicons.dev/icons?i=python)" height="42" alt="Python" />
&#x20; \<img src="[https://skillicons.dev/icons?i=streamlit](https://skillicons.dev/icons?i=streamlit)" height="42" alt="Streamlit" />
&#x20; \<img src="[https://skillicons.dev/icons?i=pandas](https://skillicons.dev/icons?i=pandas)" height="42" alt="Pandas" />
&#x20; \<img src="[https://skillicons.dev/icons?i=numpy](https://skillicons.dev/icons?i=numpy)" height="42" alt="NumPy" />
&#x20; \<img src="[https://skillicons.dev/icons?i=plotly](https://skillicons.dev/icons?i=plotly)" height="42" alt="Plotly" />
&#x20; \<img src="[https://skillicons.dev/icons?i=git](https://skillicons.dev/icons?i=git)" height="42" alt="Git" />
&#x20; \<img src="[https://skillicons.dev/icons?i=github](https://skillicons.dev/icons?i=github)" height="42" alt="GitHub" />
\</p>

| Technology  | Application                       |
| ----------- | --------------------------------- |
| Python 3.13 | Core application development      |
| Streamlit   | Interactive application interface |
| Pandas      | Data manipulation and analysis    |
| NumPy       | Numerical computation             |
| Plotly      | Interactive visualization         |
| SciPy       | Statistical computation           |
| OpenPyXL    | Excel workbook processing         |
| xlrd        | Legacy Excel file reading         |
| XlsxWriter  | Excel workbook generation         |

### Additional Dependencies

| Library      | Intended Role                      |
| ------------ | ---------------------------------- |
| Statsmodels  | Statistical modelling              |
| Scikit-learn | Machine learning and preprocessing |
| SQLAlchemy   | Database integration               |
| ReportLab    | PDF document generation            |
| pytest       | Automated testing                  |

*Additional dependencies are included in `requirements.txt`; they are not all currently used by the main application.*

## 5. Project Structure

The project follows a compact architecture to keep the application easy to configure, run, and maintain.

```text
ExcelIQ/
│
├── app.py
│   └── Main Streamlit application, analytical functions,
│       data-processing workflows and visualizations
│
├── config.py
│   └── Centralized application configuration,
│       file settings, analysis parameters and chart settings
│
├── requirements.txt
│   └── Python project dependencies
│
├── .gitignore
│   └── Excludes virtual environments, temporary files
│       and private datasets from version control
│
└── README.md
    └── Project documentation
```

## 6. Installation & Execution

### Prerequisites

- Python 3.13
- Git
- pip
- A supported operating system: Windows, macOS, or Linux

### Step 1: Clone the Repository

```bash
git clone https://github.com/Yogesh0806/ExcelIQ.git
```

### Step 2: Navigate to the Project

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

### Step 4: Activate the Environment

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

### Step 6: Launch ExcelIQ

```bash
streamlit run app.py
```

The application will be available locally at:

```text
http://localhost:8501
```

## 7. Data Processing & Privacy

ExcelIQ is designed to process uploaded datasets locally within the running Python application.

Key considerations:

- No external AI or LLM API is required.
- Dataset analysis is performed using local Python libraries.
- Original and cleaned datasets are handled separately during the application session.
- Export operations are initiated by the user.
- Uploaded files should be handled responsibly, particularly when they contain confidential or personally identifiable information.

The application should be run in an appropriately secured local environment when processing sensitive business datasets.

## 8. Performance & Design Considerations

The application incorporates several practical considerations for spreadsheet analytics:

- Configurable upload-size limits.
- Configurable dataset preview limits.
- Sampling limits for large scatter plots.
- Controlled chart category counts.
- Cached analytical calculations during Streamlit reruns.
- Session-state management for dataset and workspace persistence.
- Input validation and error handling.
- Reusable functions within the main application.

These design choices help maintain responsiveness while working with different dataset sizes.

## 9. Future Development Scope

Potential enhancements include:

- Advanced data-validation rules and profiling.
- Additional visualization and dashboard customization.
- Time-series forecasting.
- Advanced anomaly detection.
- Extended statistical modelling.
- Persistent analysis history.
- Expanded reporting and export formats.
- Automated testing and performance benchmarking.

These enhancements represent potential future development and are not claimed as existing application functionality.

## 10. Project Status

**Status:** Active Development

ExcelIQ is being developed as an integrated spreadsheet analytics application, with a focus on practical data-processing workflows, statistical analysis, interactive visualization, and accessible reporting.

## 11. Author

**Yogesh Yadav**

Data Analytics & Python | Power BI & Business Analyst

- **GitHub:** [@Yogesh0806](https://github.com/Yogesh0806)
- **LinkedIn:** [Yogesh Yadav](https://www.linkedin.com/in/yogesh-yadav-b0b457330/)
- **Project Repository:** [ExcelIQ](https://github.com/Yogesh0806/ExcelIQ)

## 12. License

No open-source license has currently been specified for this repository. All rights are reserved by default.

---

\<p align="center">   \<strong>ExcelIQ\</strong>\<br/>   Turning spreadsheet data into structured, actionable insights. \</p>
