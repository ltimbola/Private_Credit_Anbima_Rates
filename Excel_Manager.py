#%%
import os
from pathlib import Path
from datetime import datetime
import pandas as pd
from pandas.tseries.offsets import CustomBusinessDay
import xlwings as xw
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import tkinter as tk
from abc import ABC, abstractmethod

class ExcelStrategy(ABC):
    @abstractmethod
    def manipulate(self, sheet):
        pass

class DebentureStrategy(ExcelStrategy):
    def manipulate(self, sheet):
        data = sheet.range('A1:B10').options(pd.DataFrame, header=1, index=False).value
        print("Manipulando dados de Debêntures")
        return data

class CRAStrategy(ExcelStrategy):
    def manipulate(self, sheet):
        data = sheet.range('C1:D20').options(pd.DataFrame, header=1, index=False).value
        print("Manipulando dados de CRA/CRI")
        return data

class TPStrategy(ExcelStrategy):
    def manipulate(self, sheet):
        data = sheet.range('E1:F30').options(pd.DataFrame, header=1, index=False).value
        print("Manipulando dados de Títulos Públicos")
        return data
