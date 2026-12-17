# Network Capacity Planning & Analysis

An Excel-based network performance analysis and capacity planning solution, combining data analysis, traffic forecasting and automated engineering reporting.

## Project Overview

This project analyses network performance data across multiple routers and interfaces to identify utilization trends, investigate potential performance issues and assess future capacity requirements.

The analysis progresses from network-wide KPIs to individual router investigations, followed by a capacity planning tool that forecasts traffic growth and evaluates whether additional bandwidth is required.

## Analysis Workflow

### 1. Network KPI Summary

The initial analysis provides an overview of the dataset and its overall quality, including:
- Total number of records and unique routers
- Missing traffic values
- Average and peak interface utilization
- Total discards and interface errors

![KPI Summary](Screenshots/01_KPI_Summary.jpg)

### 2. Interface Utilization Analysis

Calculated maximum and average utilization for every router-interface combination to identify the most heavily utilized interfaces.

The analysis identified **R3** as the router with the highest interface utilization, making it the focus of further investigation.

![Interface Analysis](Screenshots/02_Interface_Analysis.jpg)

### 3. R3 – Traffic and Error Correlation Analysis

A more detailed investigation was performed on R3 to explore whether high interface utilization was associated with increased errors or packet discards.

The results did not show a clear correlation between traffic utilization and these error indicators.

![R3 Router Analysis](Screenshots/03_R3_Router_Analysis.jpg)

### 4. Router Error and Discard Analysis

Compared error and discard counts across all routers to identify potential network-side anomalies.

**R7 stood out significantly**, showing considerably higher error and discard counts than the other routers, indicating a potential issue requiring further technical investigation.

![Router Error Analysis](Screenshots/04_Router_Error_Analysis.jpg)

## Capacity Planning Tool

Developed an interactive Excel-based capacity planning tool that evaluates future bandwidth requirements based on configurable assumptions.

The user can define:
- Router and interface
- Expected traffic growth
- Target utilization threshold

The tool calculates forecast traffic, projected utilization, required capacity and any additional bandwidth needed.

It also provides an automated capacity status:
- Capacity Sufficient
- Capacity Upgrade Recommended
- Capacity Exceeded

![Capacity Planning](Screenshots/05_Capacity_Planning.jpg)

## Automated Engineering Reporting

The capacity planning tool includes a VBA-powered report generation workflow.  
**Note:**  
Download and open the `.xlsm` file in Microsoft Excel Desktop, and enable macros if prompted. Macros are not supported in Excel for the web.  

Two buttons automate the reporting process:

- **Generate Report:** Creates an engineering report containing the selected interface details, input parameters, current network status, forecast results, a utilization chart and an engineering recommendation.
- **Export as PDF:** Allows the generated report to be saved as a PDF document.

![Engineering Report](Screenshots/06_Engineering_Report.jpg)
![Engineering Report PDF](Screenshots/07_Engineering_Report_PDF.jpg)

## Tools & Technologies

- Microsoft Excel 2016
- Excel formulas and functions
- PivotTables
- Charts and data visualization
- Data Validation
- VBA automation
- PDF report generation

## Dataset

The project uses a synthetic network performance dataset containing:  
- 200,016 records
- 9 routers
- 27 router-interface combinations
- 5-minute sampling intervals
- 25 days of performance data
- Interface capacities of 1,000 Mbps and 10,000 Mbps

The dataset includes timestamps, interface capacity, inbound and outbound traffic, discards and errors.  
The dataset is synthetic and was created for educational and portfolio demonstration purposes. It does not represent a real production network.
