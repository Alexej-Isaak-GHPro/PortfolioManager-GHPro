'''
File: portfoliomanager_trade.py
Project: PortfolioManager
File Created: 2025-09-05 13:03:47
Author: Alexej Isaak

Last Modified: 2026-04-21 12:38:39
Modified By: Alexej Isaak

Copyright 2025 - 2025 Alexej Isaak
'''
#%% 0. Packages
# General
import pandas as pd
from ib_insync import *
import glob
import os
# Custom
import portfoliomanager_cfg as cfg

# === CONFIG ===
b_order_auto_transmit = cfg.B_ORDER_AUTO_TRANSMIT

#%% 1. Main
# Connect to TWS (adjust port if needed: 7496=live, 7497=paper)
cfg.LOGGER.info(f": Start trade submission to IBKR from _trades directory ... ")
ib = IB()
ib.connect('127.0.0.1', 7496, clientId=777)
# Collect csv files with trades data (each file is named [IBKR account number].csv and contains a line of trade information per order)
csv_files = glob.glob(os.path.join(cfg.S_PATH_PROD + cfg.S_TRADES, "*.csv"))
for file in csv_files:
    cfg.LOGGER.info(f": Sending trades from {file} ... ")
    df_trades = pd.read_csv(file)
    # Drop rows where QTY is NaN or 0
    df_trades = df_trades.dropna(subset=["QTY"])
    df_trades = df_trades[df_trades["QTY"] != 0]
    # Create and send orders
    for _, row in df_trades.iterrows():
        try:
            # Build contract
            contract = Contract()
            contract.symbol = str(row["symbol"])
            contract.secType = str(row["secType"]) if pd.notna(row["secType"]) else "STK" # STK as default
            contract.currency = str(row["currency"])
            contract.exchange = str(row["exchange"])
            # Futures and Options parameters
            if pd.notna(row.get("lastTradeDateOrContractMonth")):
                contract.lastTradeDateOrContractMonth = str(row["lastTradeDateOrContractMonth"])
            if pd.notna(row.get("strike")):
                contract.strike = float(row["strike"])
            if pd.notna(row.get("right")):
                contract.right = str(row["right"])
            # Check if contract exists
            details = ib.reqContractDetails(contract)
            if not details:
                cfg.LOGGER.info(f": Contract not found for {contract.symbol}, continuing with next ...")
                continue
            # Create and send
            order = MarketOrder(action=row["BUY/SELL"], totalQuantity=int(row["QTY"]), account=row["account"], tif="DAY")
            order.transmit = b_order_auto_transmit  # True: order directly submitted to exchange for execution | False: requires manual confirmation in TWS via 'submit' button
            s_manual_submit = ' | auto-submitted to exchange' if b_order_auto_transmit else ' | awaiting manual submit in TWS'
            placement       = ib.placeOrder(contract, order)
            cfg.LOGGER.info(f": OK | {row['account']} {row['BUY/SELL']} {row['QTY']} {row['symbol']}" + s_manual_submit)
        except Exception as e:
            cfg.LOGGER.info(f": [ORDER SUBMISSION ERROR] {e}")
# Cleanup _trades folder
for file in csv_files:
    try:
        os.remove(file)
    except Exception as e:
        cfg.LOGGER.info(f": [CSV DELETION ERROR] {e}")
if b_order_auto_transmit:
    cfg.LOGGER.info(": All CSVs processed. Trades directly submitted to TWS exchanges.")
else:
    cfg.LOGGER.info(": All CSVs processed. Orders pending in TWS.")
cfg.LOGGER.info(": SUCCESS")