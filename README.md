# Stock Market Performance Analysis and Reporting Automation with Excel VBA

## Project Overview

This project demonstrates the application of Microsoft Excel and Visual Basic for Applications (VBA) to analyse historical stock market data and automate financial performance reporting.

The VBA solution processes stock market records across multiple worksheets, calculates key financial performance indicators and generates structured summary reports.

By automating repetitive calculations and report generation, the project demonstrates how Excel VBA can improve reporting efficiency, reduce manual data processing and support financial performance analysis.

## Business Problem

Analysing historical stock market data across multiple years can be time-consuming when financial calculations and performance comparisons are performed manually.

This project addresses the need for an automated reporting solution that processes large volumes of stock data, identifies significant changes in stock performance and presents financial information in an easily understandable format.

## Project Objectives

- Automate financial data processing using Excel VBA.
- Analyse historical stock market performance across multiple years.
- Calculate key stock performance indicators.
- Identify stocks with the greatest percentage increase and decrease.
- Identify stocks with the highest trading volume.
- Apply conditional formatting to highlight financial performance.
- Generate consistent financial summary reports across multiple worksheets.
- Reduce repetitive manual calculations and reporting tasks.

## Technologies and Tools

- Microsoft Excel
- Visual Basic for Applications (VBA)
- Excel Macros
- Conditional Formatting
- Financial Data Analysis
- KPI Reporting
- Process Automation
- Git and GitHub

## Dataset Overview

The dataset contains historical stock market records organised into separate Excel worksheets, with each worksheet representing a different year.

The financial data includes stock ticker symbols, trading dates, opening and closing prices, and trading volumes.

### Key Variables

| Variable | Description |
|---|---|
| Ticker Symbol | Unique identifier for a publicly traded stock |
| Date | Date of the trading activity |
| Opening Price | Stock price at the beginning of the trading session |
| Closing Price | Stock price at the end of the trading session |
| Trading Volume | Number of shares traded during the recorded period |

## Data Analysis and Automation Workflow

### 1. Data Extraction and Processing

A VBA script was developed to loop through stock market records and extract relevant financial information.

The data processing workflow involved:

- Iterating through rows of historical stock market data.
- Identifying individual stocks using their ticker symbols.
- Retrieving opening and closing stock prices.
- Identifying the opening price at the beginning of each year.
- Identifying the closing price at the end of each year.
- Aggregating trading volumes for individual stocks.
- Processing financial records across multiple worksheets.

### 2. Financial Performance Calculations

The VBA script calculates financial performance indicators for each stock.

| Performance Indicator | Description |
|---|---|
| Ticker Symbol | Identifies the stock being analysed |
| Yearly Price Change | Difference between the year's closing and opening prices |
| Percentage Change | Percentage movement in stock price over the year |
| Total Stock Volume | Total number of shares traded during the year |

#### Yearly Price Change

Yearly Change = Year-End Closing Price − Year-Start Opening Price

#### Percentage Change

Percentage Change = (Yearly Change ÷ Year-Start Opening Price) × 100

#### Total Stock Volume

Total Stock Volume = Sum of all recorded trading volumes for an individual stock during the year.

These calculations provide a consistent method for evaluating and comparing annual stock performance.

## Key Performance Indicator Analysis

The automated VBA solution identifies three key performance indicators across the stocks recorded in each worksheet.

| KPI | Description |
|---|---|
| Greatest Percentage Increase | Stock with the highest annual percentage price increase |
| Greatest Percentage Decrease | Stock with the largest annual percentage price decline |
| Greatest Total Volume | Stock with the highest cumulative trading volume |

These indicators help highlight significant changes in stock performance and market trading activity.

## Conditional Formatting and Financial Reporting

Conditional formatting was applied to improve the readability and interpretation of financial performance reports.

- Green highlighting represents positive stock price changes.
- Red highlighting represents negative stock price changes.
- Percentage changes allow performance comparisons between stocks with different price levels.
- Summary tables provide quick access to key financial indicators.

This approach makes it easier to identify significant stock price movements without manually reviewing individual trading records.

## Multi-Worksheet Automation

A key feature of this project is the ability to execute the VBA script across multiple Excel worksheets.

Each worksheet is processed automatically to generate an individual annual stock performance summary.

The automation workflow includes:

- Identifying available worksheets within the workbook.
- Executing financial calculations across each worksheet.
- Creating consistent summary report columns.
- Applying conditional formatting.
- Identifying the highest and lowest-performing stocks by percentage change.
- Identifying stocks with the highest annual trading volume.

This functionality provides a reusable reporting solution that reduces manual intervention when analysing financial data across multiple years.

## Reporting Output

The automated solution generates the following outputs:

- Annual stock performance summary tables.
- Yearly stock price changes.
- Percentage price changes.
- Total annual trading volumes.
- Colour-coded financial performance indicators.
- Summary tables highlighting significant stock performance and trading activity.

Screenshots of the report outputs demonstrate the functionality of the VBA solution.

## Testing and Validation

A smaller stock market dataset was used during development to support efficient testing and debugging of the VBA script.

The testing process focused on:

- Verifying financial calculations.
- Checking stock ticker identification.
- Validating annual trading volume calculations.
- Confirming the accuracy of percentage changes.
- Reviewing conditional formatting.
- Testing consistent execution across multiple worksheets.

## Technical Skills Demonstrated

- Microsoft Excel
- VBA programming
- Macro development
- Financial data analysis
- Data extraction and transformation
- Data aggregation
- Statistical and financial calculations
- KPI development
- Conditional formatting
- Automated reporting
- Multi-worksheet data processing
- Process automation
- Code testing and debugging

## Business Applications

The automation techniques demonstrated in this project can be applied to a variety of business operations, including:

- Financial performance reporting.
- Investment portfolio monitoring.
- Sales performance analysis.
- Revenue and expenditure reporting.
- Business performance monitoring.
- Monthly and annual financial reporting.
- KPI tracking.
- Operational reporting.
- Repetitive spreadsheet task automation.

## Future Improvements

- Develop an interactive Excel dashboard to display stock performance.
- Create annual stock performance comparison charts.
- Investigate year-over-year stock performance trends.
- Calculate additional financial indicators, including price volatility.
- Introduce automated data quality and validation checks.
- Improve error handling for missing or invalid financial records.
- Optimise VBA performance when processing larger datasets.
- Integrate Power Query for automated data preparation.
- Export summary reports to Power BI for advanced visualisation.
- Explore automated financial reporting using Python and Pandas.

## Conclusion

This project demonstrates how Microsoft Excel and VBA can be used to automate financial data analysis, calculate performance indicators and generate structured financial reports.

By combining programming, financial calculations, data aggregation and conditional formatting, the project showcases a practical approach to transforming raw stock market data into meaningful and accessible financial performance information.

## Author

**Ola Olupeka — Data Analyst**

Excel | VBA | SQL | Python | Power BI | Financial Analytics | Reporting Automation | Business Intelligence
