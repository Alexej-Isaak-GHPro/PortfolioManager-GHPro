'''
File: portfoliomanager_run.py
Project: PortfolioManager
File Created: 2025-07-29 07:16:30
Author: Alexej Isaak

Last Modified: 2026-04-21 12:39:13
Modified By: Alexej Isaak

Copyright 2025 - 2025 Alexej Isaak
'''



#%% 0. Packages
# General
# Custom
import portfoliomanager_fun as fu

#%% 1. Main
if __name__=='__main__':
    fu.update_ibkr_data()
    fu.update_db_positions()
    fu.update_db_performance()
    fu.update_pm_files()
    fu.send_reports()
