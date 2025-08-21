#!/usr/bin/env python3
"""
PEUL Data Processor - Corrected Structure with Date Format Fix
Processes State Treasury Debt files with proper data extraction and mapping
"""

import os
import pandas as pd
import logging
from pathlib import Path
from typing import Optional, List, Tuple
import re
from datetime import datetime

# Configuration
SEARCH_DIRECTORY = '.'
OUTPUT_FILENAME = 'PEUL_DATA.xlsx'
TARGET_SHEET_NAME = 'debt by holder'

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Complete PEUL Headers (144 columns total)
PEUL_IDS = [
    "",
    "PEUL.STATETREASURYDEBT.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSRESIDENTS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.TSISSUEDINDOMESTICMARKET.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESPSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESDSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESWSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESOKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESPKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESDKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.MARKETABLESECURITIESBONDSDENOMINATEDINUSD01.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.SAVINGSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.NONMARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.NONMARKETABLESECURITIESRESTRUCTURINGBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.NONMARKETABLESECURITIESBONDSISSUEDFORBANKBGSA.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.NATIONALBANKOFPOLAND.NONMARKETABLESECURITIESBONDSDENOMINATEDINUSD91.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.TSISSUEDINDOMESTICMARKET.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESTREASURYBILLS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESOKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESPSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESSPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESDSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESWSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESKOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESTKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESCKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESPKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESDKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESIZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESTZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESWZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESDZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESPPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.MARKETABLESECURITIESBONDSDENOMINATEDINUSD01.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSOTSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSPOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSKOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSDOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSTOZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSTOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSCOIBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSROSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSEDOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.SAVINGSBONDSRODBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.NONMARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.NONMARKETABLESECURITIESRESTRUCTURINGBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.NONMARKETABLESECURITIESBONDSISSUEDFORBANKBGSA.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.NONMARKETABLESECURITIESBONDSDENOMINATEDINUSD91.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.OTHERSTATETREASURYDEBT.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICBANKINGSECTOR.TSISSUEDINFOREIGNMARKETS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.TSISSUEDINDOMESTICMARKET.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESTREASURYBILLS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESOKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESPSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESSPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESDSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESWSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESKOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESTKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESCKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESPKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESDKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESIZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESTZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESWZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESDZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESPPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.MARKETABLESECURITIESBONDSDENOMINATEDINUSD01.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSRORBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSDORBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSOTSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSPOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSKOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSDOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSTOZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSTOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSCOIBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSROSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSEDOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.SAVINGSBONDSRODBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.NONMARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.NONMARKETABLESECURITIESRESTRUCTURINGBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.NONMARKETABLESECURITIESBONDSISSUEDFORBANKBGSA.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.NONMARKETABLESECURITIESBONDSDENOMINATEDINUSD91.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.OTHERSTATETREASURYDEBT.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.DOMESTICNONBANKINGSECTOR.TSISSUEDINFOREIGNMARKETS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.TSISSUEDINDOMESTICMARKET.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESTREASURYBILLS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESOKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESPSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESSPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESDSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESWSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESKOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESTKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESCKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESPKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESDKBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESIZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESTZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESWZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESDZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESPPBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.MARKETABLESECURITIESBONDSDENOMINATEDINUSD01.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSRORBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSDORBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSOTSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSPOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSKOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSDOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSTOZBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSTOSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSCOIBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSROSBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSEDOBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.SAVINGSBONDSRODBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.NONMARKETABLESECURITIES.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.NONMARKETABLESECURITIESRESTRUCTURINGBONDS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.NONMARKETABLESECURITIESBONDSISSUEDFORBANKBGSA.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.NONMARKETABLESECURITIESBONDSDENOMINATEDINUSD91.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.TSISSUEDINFOREIGNMARKETS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSEUROPEANINVESTMENTBANK.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSTHEWORLDBANK.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSCOUNCILOFEUROPEDEVELOPMENTBANK.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSEUROPEANBANKFORRECONSTRUCTIONANDDEVELOPMENT.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSPARISCLUB.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSEUROPEANUNION.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.FOREIGNLOANSOTHERLOANS.STATETREASURYDEBTBYHOLDER.M",
    "PEUL.STATETREASURYDEBTTOWARDSNONRESIDENTS.OTHERSTATETREASURYDEBT.STATETREASURYDEBTBYHOLDER.M"
]

PEUL_DESCRIPTIONS = [
    "",
    "State Treasury debt, State Treasury debt by holder",
    "State Treasury debt towards residents, State Treasury debt by holder",
    "National Bank of Poland, State Treasury debt by holder",
    "National Bank of Poland, TS issued in domestic market, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - PS bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - DS bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - WS bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - OK bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - PK bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - DK bonds, State Treasury debt by holder",
    "National Bank of Poland, Marketable securities - Bonds denominated in USD ('01), State Treasury debt by holder",
    "National Bank of Poland, Savings bonds, State Treasury debt by holder",
    "National Bank of Poland, Non-marketable securities, State Treasury debt by holder",
    "National Bank of Poland, Non-marketable securities - Restructuring bonds, State Treasury debt by holder",
    "National Bank of Poland, Non-marketable securities - Bonds issued for Bank BGŻ S.A., State Treasury debt by holder",
    "National Bank of Poland, Non-marketable securities - Bonds denominated in USD ('91), State Treasury debt by holder",
    "Domestic banking sector, State Treasury debt by holder",
    "Domestic banking sector, TS issued in domestic market, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - Treasury bills, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - OK bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - OS bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - PS bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - SP bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - DS bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - WS bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - KO bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - TK bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - CK bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - PK bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - DK bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - IZ bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - TZ bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - WZ bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - DZ bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - PP bonds, State Treasury debt by holder",
    "Domestic banking sector, Marketable securities - Bonds denominated in USD ('01), State Treasury debt by holder",
    "Domestic banking sector, Savings bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - OTS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - POS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - KOS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - DOS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - TOZ bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - TOS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - COI bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - ROS bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - EDO bonds, State Treasury debt by holder",
    "Domestic banking sector, Savings bonds - ROD bonds, State Treasury debt by holder",
    "Domestic banking sector, Non-marketable securities, State Treasury debt by holder",
    "Domestic banking sector, Non-marketable securities - Restructuring bonds, State Treasury debt by holder",
    "Domestic banking sector, Non-marketable securities - Bonds issued for Bank BGŻ S.A., State Treasury debt by holder",
    "Domestic banking sector, Non-marketable securities - Bonds denominated in USD ('91), State Treasury debt by holder",
    "Domestic banking sector, Other State Treasury debt, State Treasury debt by holder",
    "Domestic banking sector, TS issued in foreign markets, State Treasury debt by holder",
    "Domestic non-banking sector, State Treasury debt by holder",
    "Domestic non-banking sector, TS issued in domestic market, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - Treasury bills, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - OK bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - OS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - PS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - SP bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - DS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - WS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - KO bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - TK bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - CK bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - PK bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - DK bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - IZ bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - TZ bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - WZ bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - DZ bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - PP bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Marketable securities - Bonds denominated in USD ('01), State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - ROR bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - DOR bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - OTS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - POS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - KOS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - DOS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - TOZ bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - TOS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - COI bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - ROS bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - EDO bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Savings bonds - ROD bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Non-marketable securities, State Treasury debt by holder",
    "Domestic non-banking sector, Non-marketable securities - Restructuring bonds, State Treasury debt by holder",
    "Domestic non-banking sector, Non-marketable securities - Bonds issued for Bank BGŻ S.A., State Treasury debt by holder",
    "Domestic non-banking sector, Non-marketable securities - Bonds denominated in USD ('91), State Treasury debt by holder",
    "Domestic non-banking sector, Other State Treasury debt, State Treasury debt by holder",
    "Domestic non-banking sector, TS issued in foreign markets, State Treasury debt by holder",
    "State Treasury debt towards non-residents, State Treasury debt by holder",
    "State Treasury debt towards non-residents, TS issued in domestic market, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - Treasury bills, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - OK bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - OS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - PS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - SP bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - DS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - WS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - KO bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - TK bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - CK bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - PK bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - DK bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - IZ bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - TZ bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - WZ bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - DZ bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - PP bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Marketable securities - Bonds denominated in USD ('01), State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - ROR bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - DOR bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - OTS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - POS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - KOS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - DOS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - TOZ bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - TOS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - COI bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - ROS bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - EDO bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Savings bonds - ROD bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Non-marketable securities, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Non-marketable securities - Restructuring bonds, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Non-marketable securities - Bonds issued for Bank BGŻ S.A., State Treasury debt by holder",
    "State Treasury debt towards non-residents, Non-marketable securities - Bonds denominated in USD ('91), State Treasury debt by holder",
    "State Treasury debt towards non-residents, TS issued in foreign markets, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - European Investment Bank, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - The World Bank, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - Council of Europe Development Bank, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - European Bank for Reconstruction and Development, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - Paris Club, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - European Union, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Foreign loans - other loans, State Treasury debt by holder",
    "State Treasury debt towards non-residents, Other State Treasury debt, State Treasury debt by holder"
]


def convert_date_format(date_str: str) -> str:
    """
    Convert various date formats to 'YYYY-MM' format as required by runbook.
    Handles:
    - 'Mon YYYY' format (e.g., 'Jan 2025')
    - 'YYYY-MM-DD' format (e.g., '2025-01-31')
    - 'YYYY-MM-DD HH:MM:SS' format (e.g., '2025-06-30 00:00:00')
    - Already correct 'YYYY-MM' format
    """
    if not date_str or pd.isna(date_str):
        return str(date_str)
    
    date_string = str(date_str).strip()
    
    # If already in YYYY-MM format, keep it
    if re.match(r'^\d{4}-\d{2}$', date_string):
        logging.debug(f"Date already in correct format: {date_string}")
        return date_string
    
    # Handle YYYY-MM-DD or YYYY-MM-DD HH:MM:SS format
    if re.match(r'^\d{4}-\d{2}-\d{2}', date_string):
        result = date_string[:7]  # Extract first 7 characters (YYYY-MM)
        logging.debug(f"Converted {date_string} -> {result}")
        return result
    
    # Handle 'Mon YYYY' format
    month_mapping = {
        'Jan': '01', 'Feb': '02', 'Mar': '03', 'Apr': '04',
        'May': '05', 'Jun': '06', 'Jul': '07', 'Aug': '08',
        'Sep': '09', 'Oct': '10', 'Nov': '11', 'Dec': '12'
    }
    
    try:
        if ' ' in date_string:
            parts = date_string.split()
            if len(parts) == 2:
                month_str, year_str = parts
                if month_str in month_mapping:
                    result = f"{year_str}-{month_mapping[month_str]}"
                    logging.debug(f"Converted {date_string} -> {result}")
                    return result
    except Exception as e:
        logging.warning(f"Error parsing date '{date_string}': {e}")
    
    # Try to parse as datetime and format
    try:
        dt = pd.to_datetime(date_string)
        result = dt.strftime('%Y-%m')
        logging.debug(f"Converted via datetime {date_string} -> {result}")
        return result
    except Exception as e:
        logging.warning(f"Could not parse date '{date_string}': {e}")
    
    # If all else fails, return original
    return date_string


def find_excel_file_with_sheet(directory: str, sheet_name: str) -> Optional[Path]:
    """Find Excel file containing the target sheet in directory and subdirectories"""
    logging.info(f"Searching for Excel files with '{sheet_name}' sheet in {directory} and subdirectories...")
    
    # Search recursively using rglob
    for pattern in ["**/*.xlsx", "**/*.xls"]:
        for file_path in Path(directory).rglob(pattern.split('/')[-1]):
            if not file_path.name.startswith('~') and 'PEUL_DATA' not in file_path.name:
                try:
                    logging.info(f"Checking file: {file_path}")
                    excel_file = pd.ExcelFile(file_path)
                    logging.info(f"Sheets in {file_path.name}: {excel_file.sheet_names}")
                    
                    if sheet_name in excel_file.sheet_names:
                        logging.info(f"Found target sheet '{sheet_name}' in: {file_path}")
                        return file_path
                    else:
                        logging.info(f"Sheet '{sheet_name}' not found in {file_path.name}")
                        
                except Exception as e:
                    logging.warning(f"Cannot read {file_path}: {e}")
    
    return None


def find_any_excel_file(directory: str) -> Optional[Path]:
    """Find any Excel file that can be processed"""
    logging.info(f"Looking for any Excel file in {directory} and subdirectories...")
    
    for pattern in ["**/*.xlsx", "**/*.xls"]:
        for file_path in Path(directory).rglob(pattern.split('/')[-1]):
            if not file_path.name.startswith('~') and 'PEUL_DATA' not in file_path.name:
                try:
                    logging.info(f"Found Excel file: {file_path}")
                    excel_file = pd.ExcelFile(file_path)
                    logging.info(f"Available sheets: {excel_file.sheet_names}")
                    
                    # Check if any sheet might be the right one
                    for sheet in excel_file.sheet_names:
                        if 'debt' in sheet.lower() and 'holder' in sheet.lower():
                            logging.info(f"Found potential debt by holder sheet: '{sheet}' in {file_path}")
                            return file_path, sheet
                        elif 'holder' in sheet.lower():
                            logging.info(f"Found sheet with 'holder': '{sheet}' in {file_path}")
                            return file_path, sheet
                    
                    # If no exact match, return first file and let user choose
                    return file_path, excel_file.sheet_names[0]
                        
                except Exception as e:
                    logging.warning(f"Cannot read {file_path}: {e}")
    
    return None, None


def read_debt_holder_data(file_path: Path) -> Tuple[pd.DataFrame, List[str]]:
    """Read and parse the debt by holder sheet"""
    logging.info(f"Reading '{TARGET_SHEET_NAME}' from {file_path}")
    
    # Read raw data to find structure
    raw_df = pd.read_excel(file_path, sheet_name=TARGET_SHEET_NAME, header=None)
    
    # Find data starting row by looking for "State Treasury debt" in column A
    data_start_row = None
    for idx in range(len(raw_df)):
        cell_value = raw_df.iloc[idx, 0]
        if pd.notna(cell_value) and str(cell_value).strip() == "State Treasury debt":
            data_start_row = idx
            logging.info(f"Data starts at row {idx + 1}")
            break
    
    if data_start_row is None:
        raise ValueError("Cannot find 'State Treasury debt' row")
    
    # Find time period header row (should be 1 row before data)
    time_header_row = data_start_row - 1
    
    # Extract time periods from header row and convert format
    time_periods = []
    for col_idx in range(1, len(raw_df.columns)):  # Skip column A (labels)
        time_cell = raw_df.iloc[time_header_row, col_idx]
        if pd.notna(time_cell) and str(time_cell).strip():
            original_time = str(time_cell).strip()
            converted_time = convert_date_format(original_time)
            time_periods.append(converted_time)
            logging.debug(f"Time period: {original_time} -> {converted_time}")
        else:
            break  # Stop at first empty time period
    
    logging.info(f"Found {len(time_periods)} time periods: {time_periods[0]} to {time_periods[-1]}")
    
    # Extract data series (rows starting from data_start_row)
    data_rows = []
    current_row = data_start_row
    
    while current_row < len(raw_df):
        label_cell = raw_df.iloc[current_row, 0]
        if pd.notna(label_cell) and str(label_cell).strip():
            label = str(label_cell).strip()
            
            # Extract values for this row
            values = []
            for col_idx in range(1, len(time_periods) + 1):
                value_cell = raw_df.iloc[current_row, col_idx]
                if pd.notna(value_cell):
                    try:
                        values.append(float(value_cell))
                    except (ValueError, TypeError):
                        values.append(None)
                else:
                    values.append(None)
            
            data_rows.append({'label': label, 'values': values})
            logging.info(f"Row {len(data_rows)}: {label}")
        
        current_row += 1
        
        # Stop if we have enough data series
        if len(data_rows) >= len(PEUL_IDS) - 1:  # -1 for time column
            break
    
    logging.info(f"Extracted {len(data_rows)} data series")
    return data_rows, time_periods


def create_peul_output(data_rows: List[dict], time_periods: List[str]) -> pd.DataFrame:
    """Create PEUL format output"""
    logging.info("Creating PEUL format output")
    
    num_series = min(len(data_rows), len(PEUL_IDS) - 1)
    
    # Build output data
    output_data = []
    
    # Header Row 1: PEUL IDs
    header1 = PEUL_IDS[:num_series + 1]
    output_data.append(header1)
    
    # Header Row 2: Descriptions  
    header2 = PEUL_DESCRIPTIONS[:num_series + 1]
    output_data.append(header2)
    
    # Data rows: one per time period
    for time_idx, time_period in enumerate(time_periods):
        data_row = [time_period]  # Start with time
        
        for series_idx in range(num_series):
            if series_idx < len(data_rows) and time_idx < len(data_rows[series_idx]['values']):
                value = data_rows[series_idx]['values'][time_idx]
                # Format numbers with thousand separators
                if isinstance(value, (int, float)) and value is not None:
                    formatted_value = f"{value:,.0f}" if value == int(value) else f"{value:,}"
                    data_row.append(formatted_value)
                else:
                    data_row.append(value)
            else:
                data_row.append(None)
        
        output_data.append(data_row)
    
    # Create DataFrame
    result_df = pd.DataFrame(output_data)
    
    logging.info(f"Created output: {result_df.shape[0]} rows × {result_df.shape[1]} columns")
    return result_df


def main():
    """Main processing function"""
    try:
        # Find source file
        source_file = find_excel_file_with_sheet(SEARCH_DIRECTORY, TARGET_SHEET_NAME)
        if not source_file:
            raise FileNotFoundError(f"No Excel file with '{TARGET_SHEET_NAME}' sheet found")
        
        # Read and process data
        data_rows, time_periods = read_debt_holder_data(source_file)
        
        # Create PEUL output
        peul_df = create_peul_output(data_rows, time_periods)
        
        # Save output
        output_path = Path(OUTPUT_FILENAME)
        peul_df.to_excel(output_path, index=False, header=False, engine='openpyxl')
        
        logging.info(f"SUCCESS: Output saved to {output_path}")
        logging.info(f"Dimensions: {peul_df.shape[0]} rows × {peul_df.shape[1]} columns")
        
    except Exception as e:
        logging.error(f"ERROR: {e}")
        raise


if __name__ == '__main__':
    main()