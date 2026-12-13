
Telegram-Based Automated Excel Order Management System

Project Overview

A Python-based automation system that receives food orders through a Telegram bot and automatically stores, updates, and extracts order information from an Excel workbook.

Technologies Used

- Python
- Pydroid 3
- Telegram Bot API
- OpenPyXL
- Regular Expressions
- Microsoft Excel

Key Features

1. Automatic order entry from Telegram messages.
2. Automatic token number generation.
3. Food quantity aggregation.
4. Token-range-based data extraction.
5. Excel data clearing with confirmation.

Workflow

Telegram Bot → Python Application → Excel Workbook → Automated Data Extraction

Installation

Install dependencies:

pip install -r requirements.txt

Configure the BOT_TOKEN environment variable before running.

Run:

python main.py

Developer

Karthiyan R