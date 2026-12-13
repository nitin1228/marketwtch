# MarketWatch – Trading Strategy Backtesting Engine

A web-based trading strategy backtesting application built with Node.js and Express.js for analyzing Bank Nifty Futures and Options using historical market data.

The application allows users to define rule-based trading strategies, simulate trading positions against historical price movements, and evaluate their performance through detailed Excel reports.

## Features

- Historical market data processing using Excel workbooks.
- Independent strategy configuration for Futures, Call Options (CE), and Put Options (PE).
- Configurable entry triggers based on underlying market price movements.
- Support for both long and short trading positions.
- Dynamic option strike price selection.
- Automated target and stop-loss execution.
- Management of multiple trading positions.
- Timestamp-based correlation of underlying and option prices.
- Automatic exit of open positions at a predefined market closing time.
- Individual and cumulative profit/loss calculations.
- Automated Excel report generation and download.

## Technology Stack

| Technology | Purpose |
|---|---|
| Node.js | Backend runtime |
| Express.js | Web server and API routing |
| JavaScript | Trading simulation and data processing |
| EJS | Server-side template rendering |
| jQuery | Client-side interactions and AJAX |
| Bootstrap | User interface |
| SheetJS (XLSX) | Excel data processing and report generation |
| Express File Upload | File upload handling |

## How It Works

1. The user uploads an Excel workbook containing historical market data.
2. The application establishes an initial reference price (maiden price) from the market data.
3. Entry and exit conditions are calculated using user-defined strategy parameters.
4. Historical price records are processed chronologically to identify trading opportunities.
5. Option strike prices are selected dynamically, and corresponding option premiums are retrieved.
6. Trading positions are opened, monitored, and closed according to the configured rules.
7. Individual and cumulative profits and losses are calculated.
8. A detailed Excel report is generated and downloaded.

## Installation and Setup

### Prerequisites

- Node.js
- npm

### Install Dependencies

```bash
npm install
```

### Start the Application

```bash
node index.js
```

Open the application in your browser:

```text
http://localhost:4400
```

## Input Data Format

The application accepts an Excel workbook containing historical market data for a single trading session.

The first worksheet must contain the underlying market data. Subsequent worksheets contain option prices for individual strike prices.

### Example Worksheet Names

```text
BankNifty
31900CE
31900PE
32000CE
32000PE
32100CE
32100PE
```

### Required Columns

| Column | Description |
|---|---|
| Ticker | Instrument identifier |
| Date | Trading date in Excel numeric format |
| Time | Timestamp in Excel numeric format |
| Price | Historical instrument price |
| Volume | Trading volume |
| OI | Open interest |

Historical records should be arranged in chronological order.

## Strategy Configuration

| Parameter | Description |
|---|---|
| Range | Offset used for option strike selection |
| Entry Trigger | Price movement in points relative to the reference price |
| Buy / Sell | Direction of the trading position |
| Above / Below | Entry direction relative to the reference price |
| Target | Profit-taking threshold in points |
| Stop Loss | Loss-limiting threshold in points |
| Add | Allow additional trading positions |
| Exit | Position exit configuration |

For example, an entry trigger of 50 points above a maiden price of 32,100 establishes an initial entry threshold of 32,150.

## Generated Report

The application generates an Excel report containing simulated trading activity, including:

- Instrument and position type
- Entry and exit timestamps
- Entry and exit prices
- Execution price
- Target and stop-loss levels
- Lot size
- Investment and return
- Individual profit/loss
- Cumulative profit/loss

## Technical Highlights

- Stateful, rule-based trading simulation.
- Time-series data processing across multiple worksheets.
- Dynamic instrument and strike price resolution.
- Configurable trading conditions and position lifecycle management.
- Numerical calculations and financial performance reporting.
- Asynchronous file upload and report download.
- File-based processing without requiring a database.

## Limitations

- The application is designed primarily for single-session intraday backtesting.
- Results depend on the accuracy and granularity of the supplied historical data.
- Transaction costs, brokerage, and slippage are not currently modelled.
- The lot size and trading session parameters are predefined.
- Historical market data is not included in the repository.

## Future Enhancements

- Direct CSV data import.
- Support for multiple trading sessions.
- Interactive charts and performance dashboards.
- Configurable lot sizes and trading hours.
- Brokerage and transaction cost modelling.
- Automated strategy validation and unit testing.
- Improved performance for large historical datasets.

## Disclaimer

This application is intended for educational, analytical, and software demonstration purposes. It does not execute live trades or provide investment recommendations. Historical or simulated performance does not guarantee future results.
