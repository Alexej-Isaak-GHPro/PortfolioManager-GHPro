'''
File: portfoliomanager_cfg.py
Project: PortfolioManager
File Created: 2025-06-28 22:19:07
Author: Alexej Isaak

Last Modified: 2026-04-21 12:38:54
Modified By: Alexej Isaak

Copyright 2025 - 2025 Alexej Isaak
'''



#%% 0. Packages
# General
import sys
import os
import logging
import warnings
import sqlite3 as sql
from datetime import date
# Custom

# Module Settings
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

#%% 0. Paths and Names
S_PATH_PROD           = r'D:\01_Python\PortfolioManager\prod'
S_EXP                 = r'\_exp'
S_LOG                 = r'\_log'
S_TRADES              = r'\_trades'
S_DB_PORTFOLIOMANAGER = r'\portfoliomanager.db'
S_PATH_DB_ASSETS      = r'D:\01_Python\Database\assets.db'
S_PATH_INDICATOR_XL   = r'D:\01_Python\Indicator\prod\INDICATOR.xlsm'
S_SHEETNAME_INDICATOR = 'data'

#%% 1. Logger and Input
LOGGER             = logging.getLogger('LOGGER_PORTFOLIOMANAGER')
LOG_FILE_HANDLER   = logging.FileHandler(S_PATH_PROD + S_LOG + rf"\{date.today().strftime('%Y-%m-%d')}_PortfolioManager.log", encoding='utf-8')
LOG_STREAM_HANDLER = logging.StreamHandler(sys.stdout)
LOG_FORMATTER      = logging.Formatter('%(asctime)s %(message)s', datefmt='%Y-%m-%d %H:%M:%S')
LOG_FILE_HANDLER.setFormatter(LOG_FORMATTER)
LOG_STREAM_HANDLER.setFormatter(LOG_FORMATTER)
LOGGER.addHandler(LOG_FILE_HANDLER)
LOGGER.addHandler(LOG_STREAM_HANDLER)
LOGGER.setLevel(logging.DEBUG)
# Create export folder
S_PATH_EXP = S_PATH_PROD + S_EXP + rf"\{date.today().strftime('%Y-%m-%d')}"
if not os.path.isdir(S_PATH_EXP):
    os.makedirs(S_PATH_EXP)

#%% 2. General
DB_ASSETS           = sql.connect(S_PATH_DB_ASSETS)
DB_PORTFOLIOMANAGER = sql.connect(S_PATH_PROD + S_DB_PORTFOLIOMANAGER)
        
#%% 3. Parameters
I_IBKR_FLEQXQUERY_TOKEN = 10000000000
D_IBKR_REPORT_QUERY_IDS = {'cash'      : (1333337, './/CashReportCurrency', 'toDate'),
                           'fx'        : (1333337, './/ConversionRate', 'reportDate'),
                           'nav'       : (1333337, './/EquitySummaryByReportDateInBase', 'reportDate'),
                           'positions' : (1333337, './/OpenPosition', 'reportDate'),
                           'trades'    : (1333337, './/Trade', 'dateTime')}
B_ORDER_AUTO_TRANSMIT   = False # Whether orders submitted to IBKR should be automatically transmitted to the exchange or not (in the latter case they appear in TWS with a submit-button next to them so they can be checked before sending)