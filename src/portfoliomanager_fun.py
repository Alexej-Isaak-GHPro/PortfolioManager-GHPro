'''
File: portfoliomanager_fun.py
Project: PortfolioManager
File Created: 2025-07-22 15:22:21
Author: Alexej Isaak

Last Modified: 2026-04-21 12:39:10
Modified By: Alexej Isaak

Copyright 2025 - 2025 Alexej Isaak
'''
#%% 0. Packages
# General
import gc
import warnings
import requests
import time as timed
import pandas as pd
import xlwings as xw
import win32com.client as win32
import xml.etree.ElementTree as ET
from datetime import datetime, date, time, timedelta
from pandas.tseries.offsets import BDay
# from openpyxl import load_workbook
warnings.simplefilter(action='ignore', category=FutureWarning)
# Custom
import database_1_sql_functions as sqlfu
import database_3_timeseries_class as ts # From PYTHONPATH -> "D:\01_Projects\01_Trading_&_Investing\01_Python\Database\03_Scripts"
import portfoliomanager_cfg as cfg

#%% 1. Main
def update_ibkr_data(token=cfg.I_IBKR_FLEQXQUERY_TOKEN, d_report_query_ids=cfg.D_IBKR_REPORT_QUERY_IDS, database=cfg.DB_PORTFOLIOMANAGER):
    cfg.LOGGER.info(": Initializing update of interactive brokers data ... ")
    # Parameters
    requestBase        = "https://ndcdyn.interactivebrokers.com/AccountManagement/FlexWebService"
    send_url           = requestBase + "/SendRequest"
    get_url            = requestBase + "/GetStatement"
    flex_version       = 3
    # Portfolio data
    df_pfdata          = sqlfu.select_df_from(table='portfolios', database=database)
    date_inception_min = df_pfdata['date_inception'].min()
    # Request data from interactive brokers
    for report_name, (qid, qheader, datecol) in d_report_query_ids.items():
        cfg.LOGGER.info(f": Updating {report_name} report ... ")
        # Sent request
        send_params    = {"t":token, "q":qid, "v":flex_version}
        flex_request   = requests.get(url=send_url, params=send_params)
        send_root      = ET.fromstring(flex_request.content)
        reference_code = send_root.find('.//ReferenceCode').text
        # Get response
        get_params   = {"t": token, "q": reference_code, "v": flex_version}
        max_attempts = 60
        for attempt in range(max_attempts):
            response = requests.get(get_url, params=get_params)
            xml_data = response.text
            if "<ErrorCode>" in xml_data:
                # print(f"Attempt {attempt+1}: Statement not ready, retrying in {wait_seconds} seconds...")
                timed.sleep(1)
            else:
                # print("Statement ready!")
                get_root = ET.fromstring(xml_data)
                break
        else:
            cfg.LOGGER.info(f": {report_name} report could not be updated after multiple attempts!")
            continue
        # Convert data
        summary_elements = get_root.findall(qheader)
        summary_data     = [elem.attrib for elem in summary_elements]
        df               = pd.DataFrame(summary_data)
        sql_table_name   = 'ibkr_' + report_name
        if df.empty:
            cfg.LOGGER.info(f": [NO DATA FOR {report_name} report]")
        else:
            # Adjust for sql-upload
            match report_name:
                case 'fx':
                    set_fx = set(list(sqlfu.select_df_from(table='ibkr_cash', database=database, columns='currency')['currency']))
                    df_sql = df[df['fromCurrency'].isin(set_fx)] # All currencies ever held in portfolio -> only those rates are required
                    df_sql = df_sql[df_sql[datecol]>=date_inception_min]
                case _:
                    df_sql       = df.merge(df_pfdata[['id', 'account', 'date_inception']], left_on='accountId', right_on='account', how='left')
                    df_sql       = df_sql[df_sql[datecol] >= df_sql['date_inception']]
                    df_sql       = df_sql[['id'] + [col for col in df_sql.columns if col != 'id']]
                    df_sql['id'] = df_sql['id'].astype('Int64')
                    df_sql.rename(columns={'id': 'portfolio_id'}, inplace=True)
                    df_sql.drop(columns=['account', 'date_inception'], inplace=True)
                    df_sql.sort_values(by=['portfolio_id'], kind='stable', inplace=True)
            # Find and add missing columns in sql table
            sqlfu.update_table_columns(table=sql_table_name, df=df_sql, database=database)
            # Final clean up and upload to SQL
            df_sql = df_sql.replace('', None)
            df_sql.to_sql(sql_table_name, database, index=False, if_exists='append')
    # cfg.LOGGER.info(": SUCCESS")
    
def update_db_positions(db_assets=cfg.DB_ASSETS, db_portfoliomanager=cfg.DB_PORTFOLIOMANAGER):
    cfg.LOGGER.info(": Updating portfolio positions in database ... ")
    # Assets info data
    df_universe = sqlfu.select_df_from(table='universe', database=db_portfoliomanager)
    df_db_currencies = sqlfu.select_df_from(table='currencies', columns='id, currency_code', database=db_assets).rename(columns={'id' : 'currency_id', 'currency_code' : 'currency'})
    df_db_assets     = sqlfu.select_df_from(table='assets', where_query=f"id IN {tuple(df_universe['db_assets_id'])}", columns='id, ticker_database, currency_id, ib_symbol, ib_symbol_underlying, ib_exchange_prim', database=db_assets).merge(df_db_currencies, on='currency_id').rename(columns={'id' : 'db_assets_id', 'ib_symbol' : 'symbol', 'ib_symbol_underlying' : 'underlyingSymbol', 'ib_exchange_prim' : 'listingExchange'}).drop('currency_id', axis=1)
    df_assets        = df_universe.merge(df_db_assets, on='db_assets_id')
    df_assets        = df_assets[['db_assets_id', 'symbol', 'underlyingSymbol', 'listingExchange', 'asset_class', 'asset_subclass', 'asset_region', 'asset_name', 'ticker_database', 'currency']] # NOTE: 2025-11-13 reshuffle after IB-DATA-SWITCH to not keep old column structure
    # Assets prices
    df_prices = sqlfu.select_df_from('timeseries', columns='date, asset_id, PX_LAST', where_query=f'asset_id IN {tuple(df_universe['db_assets_id'])}').rename(columns={'date' : 'reportDate', 'asset_id' : 'db_assets_id'})
    df_prices['reportDate'] = df_prices['reportDate'].astype('datetime64[ns]').dt.date
    # Trades
    df_trades_ibkr = sqlfu.select_df_from(table='ibkr_trades', where_query='assetCategory IS NOT "CASH"', database=db_portfoliomanager)
    df_trades_otc  = sqlfu.select_df_from(table='otc_trades', database=db_portfoliomanager)
    # Set 'symbol' equal to 'underlyingSymbol' NOTE 2026-02-10 : usually both are the same, but at the start of recording two assets had different values here, which later changed; older trades and position information still is keeping the old symbols but newer info has already updated values -> most actual values are used in assets.db so for proper merging this is adjusted here
    df_trades_ibkr['symbol'] = df_trades_ibkr['underlyingSymbol']
    df_trades_otc['symbol']  = df_trades_otc['underlyingSymbol']
    # Consolidate trades
    for df_trades in [df_trades_ibkr, df_trades_otc]:
        df_trades['reportDate'] = df_trades['dateTime'].astype('datetime64[ns]').dt.date
        df_trades['quantity']   = df_trades['quantity'].astype('float64')
    df_trades_agg = pd.concat([df_trades_ibkr, df_trades_otc], ignore_index=True, sort=False).sort_values(by='dateTime', ignore_index=True).merge(df_assets, on=['symbol', 'underlyingSymbol', 'listingExchange', 'currency'], how='left')
    # Calculate positions
    df_cash_ibkr      = sqlfu.select_df_from(table='ibkr_cash', database=db_portfoliomanager)
    df_positions_cash = pd.DataFrame(columns=['portfolio_id',
                                              'accountId',
                                              'reportDate',
                                              'db_assets_id',
                                              'ticker_database',
                                              'description',
                                              'asset_class',
                                              'asset_subclass',
                                              'asset_region',
                                              'asset_name',
                                              'symbol',
                                              'underlyingSymbol',
                                              'listingExchange',
                                              'isin',
                                              'position',
                                              'markPrice',
                                              'currency',
                                              'accruedInt',
                                              'positionValue',
                                              'db_assets_fx_id',
                                              'fx_ticker_database',
                                              'fxRateToBase',
                                              'positionValueBase'])
    df_positions_cash[['portfolio_id', 'accountId', 'reportDate', 'symbol', 'underlyingSymbol', 'asset_name', 'position', 'currency', 'description']] = df_cash_ibkr[['portfolio_id', 'accountId']].assign(reportDate       = pd.to_datetime(df_cash_ibkr['toDate']).dt.date,
                                                                                                                                                                                                           symbol           = None, #df_cash_ibkr['currency'] + '.EUR',
                                                                                                                                                                                                           underlyingSymbol = None, #df_cash_ibkr['currency'] + '.EUR',
                                                                                                                                                                                                           asset_name       = df_cash_ibkr['currency'],
                                                                                                                                                                                                           position         = pd.to_numeric(df_cash_ibkr['endingCash']),
                                                                                                                                                                                                           currency         = df_cash_ibkr['currency'],
                                                                                                                                                                                                           description      = 'CASH ' + df_cash_ibkr['currency'])
    df_positions_cash[['symbol', 'underlyingSymbol', 'asset_name'] + [col for col in df_assets.columns if col not in ['symbol', 'underlyingSymbol', 'asset_name']]] = df_positions_cash[['symbol', 'underlyingSymbol', 'asset_name']].merge(df_assets, on=['symbol', 'underlyingSymbol', 'asset_name'], how='left')
    # IBKR positions
    df_positions_ibkr = sqlfu.select_df_from(table='ibkr_positions', database=db_portfoliomanager)
    df_positions_ibkr['reportDate'] = df_positions_ibkr['reportDate'].astype('datetime64[ns]').dt.date
    df_positions_ibkr['position']   = df_positions_ibkr['position'].astype('float64')
    df_positions_notc               = df_positions_ibkr.sort_values(by='reportDate', ignore_index=True).merge(df_assets, on=['symbol', 'underlyingSymbol', 'listingExchange', 'currency'], how='left')
    df_positions_notc               = pd.concat([df_positions_cash, df_positions_notc[df_positions_cash.columns.intersection(df_positions_notc.columns)]], ignore_index=True)
    # Positions by trades (can be cross-checked with ibkr_positions table)
    df_positions_trades = df_trades_agg.copy().drop('fxRateToBase', axis=1) # fxRateToBase will be assigned later using FMP rates
    df_positions_trades = df_positions_trades.sort_values(by=['portfolio_id', 'db_assets_id', 'reportDate'])
    df_positions_trades['position'] = df_positions_trades.groupby(['portfolio_id', 'db_assets_id'])['quantity'].cumsum()
    df_positions_trades             = df_positions_trades.groupby(['portfolio_id', 'db_assets_id', 'reportDate'], as_index=False).last()
    df_positions_trades             = df_positions_trades.sort_values(by=['portfolio_id', 'dateTime'])
    df_positions_trades['ibCommission'] = df_positions_trades['ibCommission'].fillna(0.0)
    df_positions_changes                = pd.concat([df_positions_cash, df_positions_trades[df_positions_cash.columns.intersection(df_positions_trades.columns)]], ignore_index=True)
    # Positions by daily statement
    for s_positions_table, df_positions_source in {'positions' : df_positions_changes, 'notc_positions' : df_positions_notc}.items():
        df_positions = pd.DataFrame(index=pd.date_range(start=df_positions_cash['reportDate'].min(), end=df_positions_cash['reportDate'].max()).date).reset_index(names='reportDate').assign(mergekey='mk')
        df_positions = df_positions.merge(df_positions_source[['portfolio_id', 'db_assets_id']].drop_duplicates().assign(mergekey='mk'), on='mergekey').drop('mergekey', axis=1)
        df_positions = df_positions.merge(df_positions_source, on=['portfolio_id', 'db_assets_id', 'reportDate'], how='left')
        # FX data
        df_fx_assets = df_positions[['currency']].drop_duplicates().dropna().assign(ticker_database='G IB ' + df_positions['currency'] + 'EUR').merge(df_assets[['db_assets_id', 'ticker_database', 'symbol', 'underlyingSymbol']], on='ticker_database')
        df_positions['currency'] = df_positions[['db_assets_id']].merge(df_assets[['db_assets_id', 'currency']], on='db_assets_id', how='left')['currency']
        df_positions[['db_assets_fx_id', 'fx_ticker_database']] = df_positions[['currency']].merge(df_fx_assets, on=['currency'], how='left')[['db_assets_id', 'ticker_database']]
        # Price data
        df_prices_fx = df_positions[['reportDate', 'db_assets_fx_id']].merge(df_prices.rename(columns={'db_assets_id' : 'db_assets_fx_id'}), on=['reportDate', 'db_assets_fx_id'], how='left')
        df_prices_report = df_positions[['reportDate', 'db_assets_id']].merge(df_prices, on=['reportDate', 'db_assets_id'], how='left').groupby('db_assets_id', group_keys=False).apply(lambda group: group.ffill())
        df_positions['fxRateToBase'] = df_prices_fx['PX_LAST']#.pow(-1)
        df_positions['markPrice']    = df_prices_report['PX_LAST']
        # Trades-based data here only reports when changes happened, so it can be forward-filled. Positions-based data only reports when a position exists, so when there is no entry reported, the position is 0.
        if df_positions_source.equals(df_positions_changes):
            df_positions = df_positions.groupby(['portfolio_id', 'db_assets_id'], group_keys=False).apply(lambda group: group.ffill())
        else:
            l_ffill_cols               = df_positions.columns.difference(['position'])
            df_positions[l_ffill_cols] = df_positions.groupby(['portfolio_id', 'db_assets_id'])[l_ffill_cols].ffill()
            df_positions['position']   = df_positions['position'].fillna(0.0)
        # Calculations
        df_positions['positionValue'] = df_positions['position'].mul(df_positions['markPrice'])
        df_positions['positionValueBase'] = df_positions['positionValue'].mul(df_positions['fxRateToBase'])
        # Cleanup
        df_positions = df_positions[(df_positions['position'].notna()) & (df_positions['position'] != 0) & (pd.to_datetime(df_positions['reportDate']).dt.dayofweek < 5)].reset_index(drop=True)
        # df_positions = df_positions[(df_positions['position'].notna()) & ((df_positions['position'] != 0) | (df_positions['asset_name'].isin(l_keep_zero_assets))) & (pd.to_datetime(df_positions['reportDate']).dt.dayofweek < 5)].reset_index(drop=True) # Keep for example 'ME GO' so that portfolio files later will always have the required data for it
        df_positions['db_assets_fx_id'] = df_positions['db_assets_fx_id'].astype('int64')
        df_positions['accruedInt']      = df_positions['accruedInt'].astype('float64').fillna(0.0)
        df_positions                    = df_positions[['portfolio_id', 'accountId', 'reportDate'] + [col for col in df_positions.columns if col not in ['portfolio_id', 'accountId', 'reportDate']]].sort_values(by=['portfolio_id', 'reportDate'])
        # Export
        sqlfu.update_table_columns(table=s_positions_table, df=df_positions, database=db_portfoliomanager)
        df_positions.to_sql(s_positions_table, db_portfoliomanager, index=False, if_exists='append')
    # cfg.LOGGER.info(": SUCCESS")

def update_db_performance(db_portfoliomanager=cfg.DB_PORTFOLIOMANAGER):
    cfg.LOGGER.info(": Updating portfolio performance in database ... ")
    # Deposits and withdrawals
    df_cash_ibkr = sqlfu.select_df_from(table='ibkr_cash', columns='portfolio_id, accountId, currency, toDate, deposits, withdrawals, accountTransfers', database=db_portfoliomanager).rename(columns={'toDate' : 'reportDate'})
    df_cash_notc = sqlfu.select_df_from(table='notc_cash', columns='portfolio_id, accountId, currency, toDate, deposits, withdrawals, accountTransfers', database=db_portfoliomanager).rename(columns={'toDate' : 'reportDate'})
    df_cash_otc  = sqlfu.select_df_from(table='otc_cash', columns='portfolio_id, accountId, currency, toDate, deposits, withdrawals, accountTransfers', database=db_portfoliomanager).rename(columns={'toDate' : 'reportDate'})
    l_mergecols  = ['portfolio_id', 'accountId', 'reportDate']
    # Cash dataframe adjustment function
    def adjust_cash_df(df, suffix):
        df = df[df['currency'] == 'EUR'].drop(columns='currency')
        df[['deposits', 'withdrawals', 'accountTransfers']] = df[['deposits', 'withdrawals', 'accountTransfers']].astype('float64')
        cols_to_rename = {col: f"{col}_{suffix}" for col in df.columns if col not in l_mergecols}
        return df.rename(columns=cols_to_rename)
    # Combine depository- and withdrawal data
    df_cash_ibkr = adjust_cash_df(df_cash_ibkr, 'ibkr')
    df_cash_notc = adjust_cash_df(df_cash_notc, 'notc')
    df_cash_otc  = adjust_cash_df(df_cash_otc, 'otc')
    df_depwit    = df_cash_ibkr.merge(df_cash_otc, on=l_mergecols, how='left').merge(df_cash_notc, on=l_mergecols, how='left').fillna(0)
    # IBKR NAV
    df_nav_ibkr = sqlfu.select_df_from(table='ibkr_nav', columns='portfolio_id, accountId, reportDate, dividendAccruals, interestAccruals, total', database=db_portfoliomanager)
    df_nav_ibkr[['dividendAccruals', 'interestAccruals', 'total']] = df_nav_ibkr[['dividendAccruals', 'interestAccruals', 'total']].astype('float64')
    # PM NAV
    df_positions = sqlfu.select_df_from(table='positions', database=db_portfoliomanager)
    df_nav       = df_positions.groupby(['reportDate', 'accountId', 'portfolio_id'], as_index=False)['positionValueBase'].sum()
    df_nav       = df_nav.merge(df_nav_ibkr, on=['reportDate', 'accountId', 'portfolio_id']).rename(columns={'total' : 'nav_ibkr'})
    df_nav       = df_nav.merge(df_depwit, on=['reportDate', 'accountId', 'portfolio_id'])
    df_nav['nav'] = df_nav['positionValueBase'].add(df_nav[['dividendAccruals', 'interestAccruals']].sum(axis=1))
    # Exclude OTC trades / positions for direct comparison with IBKR
    df_notc_positions = sqlfu.select_df_from(table='notc_positions', database=db_portfoliomanager)
    df_nav_notc       = df_notc_positions.groupby(['reportDate', 'accountId', 'portfolio_id'], as_index=False)['positionValueBase'].sum()
    df_nav['nav_notc'] = df_nav_notc['positionValueBase'].add(df_nav[['dividendAccruals', 'interestAccruals']].sum(axis=1))
    df_nav['navdelta_notc-ibkr'] = df_nav['nav_notc'].sub(df_nav['nav_ibkr'])
    # Returns [r = EOD / (BOD + CF)] where CF is always added; the CF itself is either positive (deposit) or negative (withdrawal)
    l_groupcols = ['portfolio_id', 'accountId']
    l_ibkrcols  = ['withdrawals_ibkr', 'deposits_ibkr', 'accountTransfers_ibkr'] 
    l_notccols  = ['withdrawals_notc', 'deposits_notc', 'accountTransfers_notc'] 
    l_navcols   = l_ibkrcols + ['withdrawals_otc', 'deposits_otc', 'accountTransfers_otc']
    df_nav['navdelta_correction'] = df_nav['navdelta_notc-ibkr'].where(df_nav[l_ibkrcols + l_notccols].sum(axis=1) != 0, other=0) # Correction for dates where cash-transactions occur so that the navdelta between ibkr and notc is 0 (otherwise even a small difference of 1 EUR can break the performance on that day); INFO: notc cash-activity has to be based on IBKR prices!
    df_nav['r1d_ibkr']            = (df_nav['nav_ibkr'] / df_nav.groupby(l_groupcols)['nav_ibkr'].shift(1).add(df_nav[l_ibkrcols + l_notccols].sum(axis=1))).sub(1).fillna(0)
    df_nav['r1d_notc']            = (df_nav['nav_notc'] / df_nav.groupby(l_groupcols)['nav_notc'].shift(1).add(df_nav[l_ibkrcols + l_notccols].sum(axis=1)).sub(df_nav['navdelta_correction'])).sub(1).fillna(0)
    df_nav['r1d']                 = (df_nav['nav'] / df_nav.groupby(l_groupcols)['nav'].shift(1).add(df_nav[l_navcols].sum(axis=1))).sub(1).fillna(0)
    # df_nav['r1d_otc'] = ((df_nav['otcPositionValueBase'].sub(df_nav[['withdrawals_otc', 'withdrawals_otc', 'accountTransfers_ibkr', 'accountTransfers_otc']].sum(axis=1))) / df_nav.groupby(['portfolio_id', 'accountId'])['otcPositionValueBase'].shift(1)).sub(1).fillna(0) # Deactivated: otcPosValBase + nav_notc = nav, but since nav can be < nav_notc (due to otc position transfers for example where no cash is received for the positions that are given away), the otc position can become negative and returns cannot be calculated (without use of complex math)
    # Export
    sqlfu.update_table_columns(table='performance', df=df_nav, database=db_portfoliomanager)
    df_nav.sort_values(by=['portfolio_id', 'reportDate']).to_sql('performance', db_portfoliomanager, index=False, if_exists='append')
    # cfg.LOGGER.info(": SUCCESS")
    
def update_pm_files(l_data_asset_ids=[1000222, 1000221, 14699, 14685], s_path_prod=cfg.S_PATH_PROD, db_assets=cfg.DB_ASSETS, db_portfoliomanager=cfg.DB_PORTFOLIOMANAGER, s_path_indicator_xl=cfg.S_PATH_INDICATOR_XL): # l_data_asset_ids=[1000222, 1000221, 14699, 14685] --> EUREUR, USDEUR, 4GLD, SPYI (source: Interactive Brokers)
    cfg.LOGGER.info(": Starting update of portfoliomanager files ... ")
    # Aggregate base data
    df_portfolios = sqlfu.select_df_from(table='portfolios', date_columns=['date_inception', 'date_inception_nav'], database=db_portfoliomanager).set_index('id')
    df_universe   = sqlfu.select_df_from(table='universe', database=db_portfoliomanager)
    df_db_currencies = sqlfu.select_df_from(table='currencies', columns='id, currency_code', database=db_assets).rename(columns={'id' : 'currency_id', 'currency_code' : 'currency'})
    df_db_assets     = sqlfu.select_df_from(table='assets', where_query=f"id IN {tuple(df_universe['db_assets_id'])}", columns='id, ticker_database, currency_id, ib_symbol, ib_symbol_underlying, ib_exchange_prim, asset_name, ISIN', database=db_assets).merge(df_db_currencies, on='currency_id').rename(columns={'id' : 'db_assets_id', 'ib_symbol' : 'symbol', 'ib_symbol_underlying' : 'underlyingSymbol', 'ib_exchange_prim' : 'listingExchange', 'asset_name' : 'description', 'ISIN' : 'isin'}).drop('currency_id', axis=1)
    df_assets        = df_universe.merge(df_db_assets, on='db_assets_id')
    df_assets        = df_assets[['db_assets_id', 'symbol', 'underlyingSymbol', 'listingExchange', 'asset_class', 'asset_subclass', 'asset_region', 'asset_name', 'description', 'ticker_database', 'isin', 'currency']] # NOTE: 2025-11-13 reshuffle after IB-DATA-SWITCH to not keep old column structure
    df_indicators    = pd.read_excel(s_path_indicator_xl, sheet_name='data')
    date_today       = pd.Timestamp(datetime.combine(date.today(), time.min))
    date_inception_min = df_portfolios['date_inception_nav'].min()
    date_data_start    = pd.Timestamp(f'{date_inception_min.year - 1}-12-31') - timedelta(weeks=4) # Make sure there is a price for every calculation date
    date_data_end      = date_today - timedelta(days=1)
    df_prices          = pd.DataFrame(index=pd.date_range(start=date_data_start, end=date_data_end))
    asset_counter      = 1
    n_assets           = len(df_assets['ticker_database'].values)
    for db_assets_ticker in df_assets['ticker_database'].values:
        cfg.LOGGER.info(f": Getting price data for asset [{asset_counter}/{n_assets}] [{db_assets_ticker}] ... ")
        ts_asset = ts.Time_Series(ticker_database = db_assets_ticker,
                                  field           = 'PX_LAST',
                                  currency        = 'EUR',
                                  values_only     = True,
                                  print_status    = False)
        df_prices = df_prices.join(ts_asset.values_srs.rename(ts_asset.asset_id))
        asset_counter +=1
    df_prices = df_prices.ffill().dropna()
    df_prices = df_prices[df_prices.index.dayofweek < 5] # Throw out weekends
    cfg.LOGGER.info(": Updating portfolio files ... ")
    for pf_id in df_portfolios[df_portfolios['active']==1].index:
        pf_account        = df_portfolios.at[pf_id, 'account']
        pf_name           = df_portfolios.at[pf_id, 'name']
        owner_fname       = df_portfolios.at[pf_id, 'owner_first_name']
        owner_lname       = df_portfolios.at[pf_id, 'owner_last_name']
        email             = df_portfolios.at[pf_id, 'email']
        strat_id          = df_portfolios.at[pf_id, 'strategy_id']
        bm1_id            = None if pd.isna(df_portfolios.at[pf_id, 'benchmark_1_id']) else int(df_portfolios.at[pf_id, 'benchmark_1_id'])
        bm2_id            = None if pd.isna(df_portfolios.at[pf_id, 'benchmark_2_id']) else int(df_portfolios.at[pf_id, 'benchmark_2_id'])
        bm3_id            = None if pd.isna(df_portfolios.at[pf_id, 'benchmark_3_id']) else int(df_portfolios.at[pf_id, 'benchmark_3_id'])
        db_assets_id      = df_portfolios.at[pf_id, 'db_assets_id']
        db_assets_id_ibkr = df_portfolios.at[pf_id, 'db_assets_id_IBKR']
        date_inc_nav      = df_portfolios.at[pf_id, 'date_inception_nav']
        date_ret_inc      = date_inc_nav - timedelta(days=1)
        # Strategy
        df_strategy = sqlfu.select_df_from(table='strategies', where_query=f"id = {strat_id} AND date = (SELECT MAX(date) FROM strategies WHERE id = {strat_id})", date_columns=['date'], database=db_portfoliomanager)
        pf_strat_name = df_strategy['strategy_name'][0]
        # Timing indicators data
        t_tickers_indicators = tuple(set([int(identifier) for identifier in df_strategy['db_timing_indicator_id'].dropna()]))
        df_tickers_indicators = sqlfu.select_df_from('assets', columns='id, ticker_database', where_query=f"id IN {t_tickers_indicators}").rename(columns={'id' : 'asset_id'})
        df_indicators_pf      = df_indicators[df_indicators['ticker_indicator'].isin(df_tickers_indicators['ticker_database'])]
        df_indicators_pf      = df_indicators_pf.rename(columns={'asset_id' : 'db_timing_indicator_id', 'ticker_indicator' : 'ticker_database'})
        """
        # From Database (2026-02-01 : archived due to complicated logic for outdated signals; Indicator code handles this and writes the signals correctly to the INDICATOR.xlsm, so just read from there...)
        df_timeseries_indicators = sqlfu.select_df_from('timeseries', columns='asset_id, date, PX_OPEN, PX_LAST, PX_LOW, PX_HIGH', where_query=f"asset_id IN {t_tickers_indicators} AND date >= '{date_inc_nav}'")
        df_indicators_pf         = df_timeseries_indicators.merge(df_tickers_indicators, on='asset_id').sort_values('date').groupby('asset_id', as_index=False).tail(1)
        df_indicators_pf         = df_indicators_pf.rename(columns={'asset_id' : 'db_timing_indicator_id', 'PX_OPEN' : 'Timing_Signal', 'PX_LAST' : 'Timing_Value', 'PX_HIGH' : 'NEXT_RU', 'PX_LOW'  : 'NEXT_RD'})
        df_indicators_pf         = df_indicators_pf[['db_timing_indicator_id', 'ticker_database'] + [col for col in df_indicators_pf.columns if col not in ['db_timing_indicator_id', 'ticker_database']]]
        """
        # Benchmarks data
        df_benchmark_1 = sqlfu.select_df_from(table='benchmarks', where_query=f"id = {bm1_id}", date_columns=['date'], database=db_portfoliomanager) if bm1_id else pd.DataFrame(columns=['id', 'benchmark_name', 'date', 'db_assets_id', 'weight'])
        df_benchmark_2 = sqlfu.select_df_from(table='benchmarks', where_query=f"id = {bm2_id}", date_columns=['date'], database=db_portfoliomanager) if bm2_id else pd.DataFrame(columns=['id', 'benchmark_name', 'date', 'db_assets_id', 'weight'])
        df_benchmark_3 = sqlfu.select_df_from(table='benchmarks', where_query=f"id = {bm3_id}", date_columns=['date'], database=db_portfoliomanager) if bm3_id else pd.DataFrame(columns=['id', 'benchmark_name', 'date', 'db_assets_id', 'weight'])
        bm1_name       = df_benchmark_1.loc[0, 'benchmark_name'] if bm1_id else None
        bm2_name       = df_benchmark_2.loc[0, 'benchmark_name'] if bm2_id else None
        bm3_name       = df_benchmark_3.loc[0, 'benchmark_name'] if bm3_id else None
        df_benchmarks  = pd.concat([df_benchmark_1, df_benchmark_2, df_benchmark_3], ignore_index=True)
        # Positions data
        df_positions = sqlfu.select_df_from(table='positions', where_query=f"portfolio_id = {pf_id} AND reportDate = (SELECT MAX(reportDate) FROM positions WHERE portfolio_id = {pf_id})", date_columns=['reportDate'], database=db_portfoliomanager)
        date_report  = df_positions['reportDate'].min()
        date_ret_mtd = date_report.replace(day=1) - pd.Timedelta(days=1)
        date_ret_ytd = pd.Timestamp(f'{date_report.year - 1}-12-31')
        # Assets prices
        date_prices = min(date_ret_inc, date_ret_ytd) - timedelta(weeks=4) # Make sure there is a price for every calculation date
        l_ids_pf  = list(dict.fromkeys(list(df_positions['db_assets_id']) + list(df_benchmarks['db_assets_id']) + list(df_strategy['db_assets_id']) + l_data_asset_ids))
        l_ids_pf  = [i_id for i_id in l_ids_pf if i_id != 0] # The IBKR benchmark has a 0 id
        df_prices_pf = pd.DataFrame(index=pd.date_range(start=date_prices, end=date_report)).join(df_prices[l_ids_pf]).dropna()
        # Add 0-positions to portfolios where some required assets are not (anymore) in the portfolio, because the excel-files rely on the information (e.g. 'ME GO' information is always needed so the METALS allocations are correctly calculated)
        for asset_id in l_ids_pf:
            if asset_id not in df_positions['db_assets_id'].values:
                df_missing_asset = df_assets[df_assets['db_assets_id'] == asset_id]
                df_positions     = pd.concat([df_positions, df_missing_asset], ignore_index=True, sort=False)
                idx_asset        = df_positions.index[df_positions["db_assets_id"] == asset_id][0]
                df_positions.at[idx_asset, 'markPrice'] = df_prices_pf.loc[date_report, asset_id]
                s_asset_ccy                             = df_positions.at[idx_asset, "currency"]
                df_ccy_data                             = df_positions[(df_positions["currency"] == s_asset_ccy) & (df_positions['db_assets_id'] != asset_id)]
                df_positions.loc[idx_asset, ['db_assets_fx_id', 'fx_ticker_database', 'fxRateToBase']] = df_ccy_data.iloc[0][['db_assets_fx_id', 'fx_ticker_database', 'fxRateToBase']].values
                df_positions.loc[idx_asset, ['position', 'accruedInt', 'positionValue', 'positionValueBase']] = 0
                df_positions[['reportDate', 'portfolio_id', 'accountId']]                                     = df_positions[['reportDate', 'portfolio_id', 'accountId']].ffill()
        # Performance
        df_performance = sqlfu.select_df_from(table='performance', where_query=f"portfolio_id = {pf_id}", date_columns=['reportDate'], database=db_portfoliomanager)
        l_accrualcols  = ['dividendAccruals', 'interestAccruals']
        df_performance[l_accrualcols] = df_performance[l_accrualcols].astype('float64')
        pf_accruals                   = df_performance.set_index('reportDate').at[date_report, 'dividendAccruals'] + df_performance.set_index('reportDate').at[date_report, 'interestAccruals']
        # Metrics
        df_metrics = pd.DataFrame(index=pd.Index(['ACCOUNT'], name='metric'), columns=['val'])
        df_metrics.at['ACCOUNT', 'val']           = pf_account
        df_metrics.at['OWNER_FNAME', 'val']       = owner_fname
        df_metrics.at['OWNER_LNAME', 'val']       = owner_lname
        df_metrics.at['EMAIL', 'val']             = email
        df_metrics.at['PORTFOLIO_name', 'val']    = pf_name
        df_metrics.at['STRATEGY_name', 'val']     = pf_strat_name
        df_metrics.at['BM1_name', 'val']          = bm1_name
        df_metrics.at['BM2_name', 'val']          = bm2_name
        df_metrics.at['BM3_name', 'val']          = bm3_name
        df_metrics.at['date_pf_inception', 'val'] = date_inc_nav.date()
        df_metrics.at['reportDate', 'val']        = date_report.date()
        df_metrics.at['NAV', 'val']               = df_performance.set_index('reportDate').at[date_report, 'nav']
        df_metrics.at['NAV_IBKR', 'val']          = df_performance.set_index('reportDate').at[date_report, 'nav_ibkr']
        df_metrics.at['ACCRUALS', 'val']          = pf_accruals
        df_metrics.at['PF_DB_ASSETS_ID', 'val']      = db_assets_id
        df_metrics.at['PF_DB_ASSETS_ID_IBKR', 'val'] = db_assets_id_ibkr
        # Performance (EUR)
        d_return_dates = {'1D'  : date_report - timedelta(days=1),
                          '1W'  : date_report - timedelta(weeks=1),
                          'MTD' : date_ret_mtd,
                          'YTD' : date_ret_ytd,
                          'SI'  : date_ret_inc}
        # Portfolio time series
        df_pf_cumrets = df_performance.loc[df_performance['reportDate'] >= date_inc_nav - BDay(1) - timedelta(seconds=1), ['reportDate', 'r1d', 'r1d_ibkr']].set_index('reportDate')
        df_pf_cumrets.iloc[0] = 0
        df_pf_cumrets         = df_pf_cumrets.add(1).cumprod().sub(1).rename(columns={'r1d' : 'PORTFOLIO', 'r1d_ibkr' : 'IBKR'})
        df_cumrets            = df_pf_cumrets.copy()
        # Benchmark time series
        bmcounter = 1
        copycounter = 0 # Even if a benchmark already exists in the dataframe, it should still be copied (to not break .xlsm charts)
        for df_bm, bm_name in [(df_benchmark_1, bm1_name), (df_benchmark_2, bm2_name), (df_benchmark_3, bm3_name)]:
            if bm_name:
                bmcounter += 1
                copycounter +=1 if bm_name in df_cumrets.columns else 0
                if copycounter > 0:
                    bm_col_name = f'{bm_name}_{copycounter}'
                    df_metrics.at[f'BM{bmcounter}_name', 'val'] = bm_col_name
                else:
                    bm_col_name = bm_name
                if bm_name == 'IBKR':
                    df_cumrets = df_cumrets[['IBKR']].rename(columns={"IBKR": bm_col_name})
                else:
                    l_bm_assets_ids = list(set(df_bm['db_assets_id']))
                    df_bm_prices    = pd.DataFrame(index=df_pf_cumrets.index).join(df_prices.loc[:, l_bm_assets_ids]).ffill().dropna()
                    if df_bm_prices.empty:
                        df_bm_ts[bm_col_name] = 1.0
                    else:
                        df_bm_weights = df_bm[['date', 'db_assets_id', 'weight']].pivot(index='date', columns='db_assets_id', values='weight').sort_index().fillna(0)
                        df_bm_weights = pd.DataFrame(index=pd.date_range(start=df_bm_weights.index.min(), end=df_bm_prices.index.max())).join(df_bm_weights).ffill()
                        # Create slices for each rebalancing date, calculate BH performance for each slice, then join them together into final cumulative return series                    
                        l_rebal_dates = [dt_rebaldate for dt_rebaldate in sorted(df_bm['date'].unique()) if dt_rebaldate <= date_report]
                        l_bm_rebal_dfs = []
                        dt_bm_start    = l_rebal_dates[0]
                        bm_price       = 1.0  # cumulative benchmark value
                        for i, dt_rebal in enumerate(l_rebal_dates):
                            # Slice prices from start to day before next rebalance, or until the last price for the last interval
                            if i + 1 < len(l_rebal_dates):
                                dt_bm_end = l_rebal_dates[i + 1]
                                idx_dates_slice = (df_bm_prices.index >= dt_bm_start) & (df_bm_prices.index < dt_bm_end)
                            else:
                                # last interval goes until the end of df_bm_prices
                                idx_dates_slice = df_bm_prices.index >= dt_bm_start
                            # Calculate cumulated returns of single assets for BH performance
                            df_bm_prices_slice = df_bm_prices.loc[idx_dates_slice]
                            srs_bm_weights_slice = df_bm_weights.loc[dt_rebal]
                            if not df_bm_prices_slice.empty:
                                df_assets_cumrets_slice = df_bm_prices_slice.div(df_bm_prices_slice.iloc[0]) # Normalize prices = get cumulated returns (based on 1)
                                df_bm_cumret_slice      = df_assets_cumrets_slice.mul(srs_bm_weights_slice).sum(axis=1).mul(bm_price) # Calculate benchmark portfolio returns and re-normalize to previous benchmark price
                                df_bm_cumret_slice      = df_bm_cumret_slice.loc[dt_rebal:] if i > 0 else df_bm_cumret_slice
                                l_bm_rebal_dfs.append(df_bm_cumret_slice)
                                # Update values for next slice
                                dt_bm_start = df_bm_cumret_slice.index[-1]
                                bm_price    = df_bm_cumret_slice.iloc[-1]
                        # Join benchmark time series slices to cumulative return series
                        df_bm_ts = pd.concat(l_bm_rebal_dfs)
                        df_cumrets = df_cumrets.join(df_bm_ts.rename(bm_col_name).sub(1))
        # Returns (EUR)
        df_rets = df_cumrets.add(1).div(df_cumrets.add(1).shift(1)).sub(1).fillna(0)
        for period, date_start in d_return_dates.items():
            # Portfolios
            date_start_ts_ret = df_cumrets[df_cumrets.index <= date_start].index.max() if date_start >= date_inc_nav else df_cumrets[df_cumrets.index <= date_inc_nav - timedelta(seconds=1)].index.max()
            for portfolio in ['PORTFOLIO', 'IBKR'] + [bm_name for bm_name in [bm1_name, bm2_name, bm3_name] if bm_name]:
                df_metrics.at[f'{portfolio}_{period}', 'val'] = df_cumrets.loc[date_report].add(1).div(df_cumrets.loc[date_start_ts_ret].add(1)).sub(1)[portfolio]
            # Single assets
            l_ret_labels = [f'{col}_{period}' for col in df_prices_pf.columns]
            date_start_ret = df_prices_pf[df_prices_pf.index <= date_start].index.max()
            df_prices_period = df_prices_pf.loc[df_prices_pf.index >= date_start_ret]
            df_returns       = df_prices_period.div(df_prices_period.shift(1)).fillna(1).sub(1)
            df_metrics       = df_metrics.reindex(df_metrics.index.union(l_ret_labels, sort=False))
            df_metrics.loc[l_ret_labels, 'val'] = df_returns.add(1).cumprod().sub(1).iloc[-1].values
        # Data (EUR) for later live return calculations
        d_liveprice_dates = {'PXLIVE_EUR_1D'  : date_today - timedelta(days=1),
                             'PXLIVE_EUR_1W'  : date_today - timedelta(weeks=1),
                             'PXLIVE_EUR_MTD' : date_ret_mtd,
                             'PXLIVE_EUR_YTD' : date_ret_ytd,
                             'PXLIVE_EUR_SI'  : date_ret_inc}
        for period, date_live in d_liveprice_dates.items():
            df_metrics.loc[f'DATE_{period}', 'val'] = date_live.date()
            # df_metrics.at['NAV', 'val']             = df_performance.set_index('reportDate').at[date_live, 'nav']
            # df_metrics.at['NAV_IBKR', 'val']        = df_performance.set_index('reportDate').at[date_live, 'nav_ibkr']
            l_price_labels                          = [f'{col}_{period}' for col in df_prices_pf.columns]
            date_live_available                     = df_prices_pf[df_prices_pf.index <= date_live].index.max()
            prices_live                             = df_prices_pf.loc[date_live_available]
            df_metrics                              = df_metrics.reindex(df_metrics.index.union(l_price_labels, sort=False))
            df_metrics.loc[l_price_labels, 'val']   = prices_live.values
        # Update SQL portfolio time series
        df_sql = df_cumrets.mul(100).add(100).reset_index().rename(columns={'reportDate' : 'date'})
        df_sql_pf = df_sql[['date', 'PORTFOLIO']].rename(columns={'PORTFOLIO' : 'PX_LAST'}).assign(asset_id=db_assets_id)
        df_sql_pf_ibkr = df_sql[['date', 'IBKR']].rename(columns={'IBKR' : 'PX_LAST'}).assign(asset_id=db_assets_id_ibkr)
        df_sql_pf.to_sql('timeseries', db_assets, index=False, if_exists='append')
        df_sql_pf_ibkr.to_sql('timeseries', db_assets, index=False, if_exists='append')
        # Clean 'ib_'-prefix from asset / position data
        l_ibunique_columns = ['symbol', 'underlyingSymbol', 'listingExchange']
        df_assets[l_ibunique_columns]    = df_assets[l_ibunique_columns].apply(lambda col: col.str.replace(r'^ib_', '', regex=True))
        df_positions[l_ibunique_columns] = df_positions[l_ibunique_columns].apply(lambda col: col.str.replace(r'^ib_', '', regex=True))
        # Export to excel files
        workbook = xw.Book(s_path_prod + rf'\PM_{pf_name}.xlsm')
        for sheet_name in ['assets', 'strategy', 'indicators', 'benchmarks', 'positions', 'timeseries', 'returns', 'metrics']:
            worksheet = workbook.sheets[sheet_name]
            last_row = worksheet.cells.last_cell.row
            last_col = worksheet.cells.last_cell.column
            worksheet.range("A1", (last_row, last_col)).clear_contents()
        workbook.sheets['assets'].range("A1").options(index=False).value     = df_assets
        workbook.sheets['strategy'].range("A1").options(index=False).value   = df_strategy.assign(date=df_strategy['date'].dt.date)
        workbook.sheets['indicators'].range("A1").options(index=False).value = df_indicators_pf
        workbook.sheets['benchmarks'].range("A1").options(index=False).value = None if df_benchmarks.empty else df_benchmarks.assign(date=df_benchmarks['date'].dt.date)
        workbook.sheets['positions'].range("A1").options(index=False).value  = df_positions.assign(reportDate=df_positions['reportDate'].dt.date)
        workbook.sheets['timeseries'].range("A1").options(index=False).value = df_cumrets.reset_index().assign(reportDate=df_cumrets.index.date)
        workbook.sheets['returns'].range("A1").options(index=False).value    = df_rets.reset_index().assign(reportDate=df_rets.index.date)
        workbook.sheets['metrics'].range("A1").options(index=True).value     = df_metrics
        workbook.save()
        workbook.close()
        cfg.LOGGER.info(f": {pf_name} time series data updated in database and PM_{pf_name}.xlsm updated to {date_report.date()}")
    # cfg.LOGGER.info(": SUCCESS")
    
def send_reports(s_path_prod=cfg.S_PATH_PROD, db_portfoliomanager=cfg.DB_PORTFOLIOMANAGER):
    cfg.LOGGER.info(": Sending PortfolioManager reports ... ")
    def get_or_open_app(prog_id):
        """Try to attach to a running COM app; if not running, start it.
        Returns: (app_object, was_already_running: bool)
        """
        try:
            # Attach to already running instance
            app = win32.GetActiveObject(prog_id)
            return app, True
        except Exception:
            # Not running → create a new instance
            app = win32.Dispatch(prog_id)
            return app, False 
    # Start up Outlook (if not already open)
    outlook, outlook_was_running = get_or_open_app("Outlook.Application")
    # Start up Excel (if not already open)
    excel, excel_was_running = get_or_open_app("Excel.Application")
    excel.Visible            = False  # Change to True if you want to see it
    # Get portfolio data
    df_portfolios = sqlfu.select_df_from(table='portfolios', date_columns=['date_inception', 'date_inception_nav'], database=db_portfoliomanager).set_index('id')
    l_pf_names    = list(df_portfolios.loc[df_portfolios['auto_report']==1, 'name'])
    # Excel
    macro_name = 'Module3.ExportReportAndSendEmail'
    for pf_name in l_pf_names:
        wb = excel.Workbooks.Open(s_path_prod + rf'\PM_{pf_name}.xlsm')
        excel.Application.Run(macro_name, True) # Pass True to tell VBA "this is Python" so it is python and not VBA that closes the workbook (argument is programmed within VBA macro)
        wb.Close(SaveChanges=False)
    # Outlook
    timed.sleep(len(l_pf_names) * 1)  # Wait 1 second per workbook to make sure the emails are generated
    l_inspectors = [outlook.Inspectors.Item(inspector_count + 1) for inspector_count in range(outlook.Inspectors.Count)]
    for inspector in l_inspectors:
        timed.sleep(2)
        mail = inspector.CurrentItem
        if mail.Subject.startswith("Portfoliobericht - "):
            mail.Send()
    # Cleanup
    if not excel_was_running:
        excel.Quit() # outlook.Quit() does not exist -> leave Outlook open
    del wb
    del excel
    del l_inspectors
    del inspector
    del mail
    del outlook
    gc.collect()
    cfg.LOGGER.info(rf": Created and sent reports for {l_pf_names}")
    cfg.LOGGER.info(": SUCCESS")
# %%
