#!/usr/bin/env python
# coding: utf-8

# In[1]:


# !pip install msoffcrypto-tool


# In[2]:


#!python -m pip install pipreqs


# In[3]:


#!python -m pipreqs.pipreqs . --force --encoding=utf-8 --ignore pump,venv,.venv,env,__pycache__,.ipynb_checkpoints


# In[4]:


#!pip freeze > requirements_full.txt


# In[ ]:


import pandas as pd
import numpy as np
import math
from datetime import datetime
import os
import threading
import time
import psutil
from pathlib import Path
import msoffcrypto
from io import BytesIO

from win32com.client import Dispatch
import win32com.client
import glob
import shutil

from tkinter import font
import tkinter as tk 
from tkinter import *
from PIL import Image,ImageTk

from tkinter import messagebox, ttk, CENTER, W, NO
import openpyxl
from openpyxl.workbook import Workbook
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from bisect import bisect_left
from time import time

import warnings
warnings.filterwarnings('ignore')
#######################################################################################################
#data_path = 'data/'
reports_path = 'reports/'
output_file_name = reports_path + 'CURVE_FINAL.xlsx'
output_pdf_name = reports_path + 'CURVE_FINAL.pdf'

TEMP_DIR = "temp"
os.makedirs(TEMP_DIR, exist_ok=True)
#======================================================================================================   
df = pd.read_excel('set_default_values.xlsx', sheet_name='parameters')
if not df.empty:
    default = df.iloc[0].tolist()
    if len(default) >= 9:
        higher_margin, lower_margin, shut_off_factor, flow_unit, voltage, market, low_trim, high_trim, brand = default[:9]
    else:
        print("Error: Not enough columns in the sheet")
else:
    print("Error: Empty DataFrame")  
#print(brand)
#if brand == 'ADMIN':

#======================================================================================================   
if isinstance(flow_unit, str):
    flow_unit = flow_unit.strip()  # Remove any accidental spaces

    if flow_unit == 'm3/hr':
        flow_fac, effy_fac = 0.06, 367
    elif flow_unit == 'LPM':
        flow_fac, effy_fac = 1, 6120
    else:
        print(f"Warning: Unexpected flow_unit '{flow_unit}', using default values")
        flow_fac, effy_fac = None, None  # Or set to some default values
else:
    print("Error: flow_unit is not a valid string")
    flow_fac, effy_fac = None, None
#======================================================================================================   
df = pd.read_excel('set_default_values.xlsx', sheet_name = 'no_trim')
no_trim = df['SERIES'].tolist()

# def is_expired(expiry_date_str):
#     expiry_date = datetime.strptime(expiry_date_str, '%d-%m-%Y')
#     current_date = datetime.now()    
#     return current_date > expiry_date

# df = pd.read_excel('set_default_values.xlsx', sheet_name = 'date')
# expiry_date_str = df['Date'].dt.strftime('%d-%m-%Y').tolist()[0]
# authorization = 'invalid' if is_expired(expiry_date_str) else 'valid'

df = pd.read_excel('set_default_values.xlsx', sheet_name = 'Construction')
version_dicty = dict(zip(df['Constrution'], df['Abbreviation']))

df = pd.read_excel('set_default_values.xlsx', sheet_name = 'brand_defaults')
brand_details = { row['Brand']: (row['Logo'] + '.png', row['Title']) for _, row in df.iterrows() }
brand_image, brand_name = brand_details.get(brand, ('default', 'Unknown Brand'))

brand_image, brand_name = brand_details.get(brand, ('default.png', 'Unknown Brand'))  
#======================================================================================================   
def model_convert(convert_df, dsn_df):
    model_mapping = dsn_df.set_index('Pump Model')['DSN Pump Model'].to_dict()
    series_mapping = dsn_df.set_index('Series')['DSN Series'].to_dict()

    result_df = convert_df.copy()
    result_df['Pump Model'] = result_df['Pump Model'].map(model_mapping)
    result_df['Series'] = result_df['Series'].map(series_mapping)
    result_df = result_df[result_df['Series'].notna()]
    return result_df
#======================================================================================================   
def series_convert(convert_df, dsn_df):
    series_mapping = dsn_df.set_index('Series')['DSN Series'].to_dict()

    result_df = convert_df.copy()
    result_df['Series'] = result_df['Series'].map(series_mapping)
    result_df = result_df[result_df['Series'].notna()]
    return result_df
# #########################################################################################################
# ################################################# Initialization ########################################
# #########################################################################################################
# # Define file paths
# data_path = 'data/'
# master_file = data_path + "Master Data pump.xlsx"
# cs_bom_file = data_path + "CSD_BOM_Master Data.xlsx"

# # Define sheet names
# sheet_names = {
#     "data_sheet": ("Pump_Data_base", 1),
#     "moc_sheet": ("MOC", 0),
#     "other_sheet": ("MOC_Voltage", 0),
#     "image_sheet": ("IMAGE DATA", 1),
#     "curve_sheet": ("Curve Data", 0),
#     "cable_sheet" : ("Size of cable", 1),
#     "motor_sheet" : ("Motor_Data_Base",1),
#     "flange_sheet" : ("Flange Details",1)
# }

# try:
#     with open(master_file, "rb") as f:
#         office_file = msoffcrypto.OfficeFile(f)
#         office_file.load_key(password="dppl2025")  # Replace with actual password if needed
#         decrypted_file = BytesIO()
#         office_file.decrypt(decrypted_file)
#         data_file = decrypted_file
# except msoffcrypto.exceptions.DecryptionError:
#     data_file = master_file
# #======================================================================================================   
# def load_sheet(source, sheet_name, skiprows=0):
#     try:
#         return pd.read_excel(source, sheet_name=sheet_name, skiprows=skiprows, engine="openpyxl")
#     except Exception as e:
#         print(f"Error loading '{sheet_name}': {e}")
#         return pd.DataFrame()

# # Load sheets
# master_df = load_sheet(data_file, *sheet_names["data_sheet"])
# master_df.columns = master_df.columns.str.title()
# master_df = master_df[master_df['Impeller Dia'] != 0]
# master_df = master_df[~master_df['Impeller Dia'].isnull()]
# master_df['Capacity'] = master_df['Capacity'] * flow_fac
# dppl_dict = dict(zip(master_df['Pump Model'], master_df['Series']))

# if brand == 'DSN':
#     dsn_df = pd.read_excel('data/DSN combined.xlsx')
#     dsn_df = dsn_df[['DPPL Pump Model', 'DSN Pump Model', 'DSN Series']]
#     dsn_df = dsn_df.rename(columns = {'DPPL Pump Model': 'Pump Model'})

#     dsn_df = pd.merge(dsn_df, master_df[['Pump Model', 'Series']], on = 'Pump Model', how = 'left')
#     dsn_df = dsn_df[dsn_df['Series'].notna()]
#     dsn_dppl_dict = dict(zip(dsn_df['DSN Pump Model'], dsn_df['Series']))
#     dsn_dppl_prod = dict(zip(dsn_df['DSN Pump Model'], dsn_df['Pump Model']))
#     #print(dsn_dppl_dict, dsn_dppl_prod)  ### Debug

# if brand == 'ALL PUMPS':
#     df = pd.read_excel('set_default_values.xlsx', sheet_name = 'privilages')
#     privilages = df[brand].tolist()
#     master_df = master_df[master_df['Segment'].isin(privilages)]
# #======================================================================================================   
# image_df = load_sheet(data_file, *sheet_names["image_sheet"])
# image_df.columns = image_df.columns.str.title()

# perform_df = load_sheet(data_file, *sheet_names["curve_sheet"])
# perform_df['Q'] = perform_df['Q'] * flow_fac
# perform_df.columns = perform_df.columns.str.title()
# image_df.to_excel('temp/image_df1.xlsx')

# if brand == 'DSN':
#     master_df = model_convert(master_df, dsn_df)
#     master_df = master_df[master_df['Pump Model'].notna()]
#     #image_df = model_convert(image_df, dsn_df)
#     perform_df = model_convert(perform_df, dsn_df)

# moc_df = load_sheet(data_file, *sheet_names["moc_sheet"])
# series_df = load_sheet(data_file, *sheet_names["other_sheet"])
# other_df = load_sheet(data_file, *sheet_names["other_sheet"])
# motor_df = load_sheet(data_file, *sheet_names["motor_sheet"])
# cable_df = load_sheet(data_file, *sheet_names["cable_sheet"])
# other_df = other_df[['Series', 'VARIANT', 'VOLTAGE']]

# if brand == 'DSN':
#     moc_df = series_convert(moc_df, dsn_df)
#     series_df = series_convert(series_df, dsn_df)
#     #other_df = series_convert(other_df, dsn_df)
#     cable_df = series_convert(cable_df, dsn_df)

# flange_df = load_sheet(data_file, *sheet_names["flange_sheet"])

# master_df.to_excel('temp/master_df.xlsx')
# perform_df.to_excel('temp/perform_df.xlsx')
# image_df.to_excel('temp/image_df.xlsx')
# cable_df.to_excel('temp/cable_df.xlsx')
# motor_df.to_excel('temp/motor1_df.xlsx')
# #======================================================================================================   
# perform_df =  perform_df.drop(['Imp Dia'], axis = 1)
# curve_models = perform_df['Pump Model'].unique().tolist()
# csd_bom_df = pd.read_excel(cs_bom_file)

# models = perform_df['Pump Model'].unique().tolist()
# #prod_dict = dict(zip(master_df['Segment'], master_df['Pump Model']))
# segments = master_df['Segment'].unique().tolist()
# segments.insert(0, 'Select Application ')

# pump_duty_df = master_df[['Bom Code', 'Pump Model', 'Capacity', 'Head', 'Pump Efficiency At Duty Point', 
#                           'Rated Voltage']]
# pump_duty_df['Capacity'] = pump_duty_df['Capacity'] * flow_fac 
############################################## Initialize  #####################################
class initialize():
    duckfoot = "Without Duckfoot"
    series = ""
    duckfoot_series = ['UNCLOG_PLUS_SERIES', 'Waste_Water_3-12hp', 'Waste_Water_15-120hp', 'WC_SERIES',
                       'MW_SERIES_Upto-2hp-1', 'MW_SERIES_Upto-2hp-3', 'MW_SERIES_3-5hp']

    template_file_1 = 'Template_Double_Dia_6_GRA.xlsx'
    break_rows_1 = [55, 101, 150, 191]
    end_row_1 = 240

    template_file_2_1 = 'Template_Double_Dia_6.xlsx'
    template_file_2_2 = 'Template_Single_Dia_6.xlsx'
    break_rows_2 = [55, 101, 125]
    end_row_2 = 177
############################################## Window Configuration #####################################
class winConfig:
    def __init__(self, win, title_text, bottom_text):
        self.win = win
        self.title_text = title_text
        self.bottom_text = bottom_text
        self.window_height = 780
        self.window_width = 1200
        self.line_dist = 40
        self.label_format = {'font' : ('Calibri 14'), 'bg' : "#ECE6F9", 'anchor':"w", 'justify' :"left"}
    #==================================================================================================   
    def config_window(self):
        global style, myfont, window_width, window_height, style, result_bg

        self.win.title('')
        screen_width= self.win.winfo_screenwidth()               
        screen_height= self.win.winfo_screenheight()    
        window_width = self.window_width

        y_shift = int((screen_height-self.window_height)/2)
        x_cordinate = int((screen_width/2) - (self.window_width/2))
        y_cordinate = int((screen_height/2) - (self.window_height/2)-y_shift)
        self.win.geometry("{}x{}+{}+{}".format(self.window_width, self.window_height, x_cordinate, y_cordinate))
        self.win.resizable(0,0)
        self.win.configure(bg='#C8C8FA')
        myfont = ('Calibri', 14)
        style = ttk.Style()
        self.header_footer()
    #==================================================================================================   
    def header_footer(self):
        global bg_pic, ies_pic

        header_height = 50
        background_width = self.window_width
        background_height = self.window_height - 2 * header_height

        title_format = {'font' : ('Calibri 20 bold'), 'bg' : "#5A5ACD", 'fg' : "#FFFFFF"}
        xpos, ypos, wd, ht = 0, 0, self.window_width, header_height
        titleBar = self.create_frame_win(self.title_text, xpos, ypos, wd, ht, title_format)

        try:
            image = Image.open(r'data/dppl_bg.jpg')
            resized_image = image.resize((background_width, background_height-85), Image.Resampling.LANCZOS)
            bg_pic = ImageTk.PhotoImage(resized_image)

            imageBar = tk.Label(self.win, image = bg_pic)
            imageBar.place(x = 0, y = 90, width = background_width, height = background_height)
        except:
            pass

        title_format = {'bd' : 5, 'font' : ('Calibri 14 bold'), 'bg' : "#5A5ACD", 'fg' : "#FFFFFF",
                        'anchor' : "e"}
        xpos, ypos, wd, ht = 0, self.window_height-header_height, self.window_width, header_height
        bottomBar = self.create_frame_win(self.bottom_text, xpos, ypos, wd, ht, title_format) 

        try:
            image = Image.open(r'data/IESLOGO.ico')
            resized_image = image.resize((50, 50), Image.Resampling.LANCZOS)
            ies_pic = ImageTk.PhotoImage(resized_image)

            bottomBar = tk.Label(self.win, image = ies_pic)
            bottomBar.place(x = 0, y = self.window_height-header_height, width = 50, height = 50)
        except:
            pass
    #==================================================================================================   
    def display_message(self):
        global wait_frame, wait_btn

        final_output = [f"Please Wait!!! Initializing master data...."] 
        wait_frame = self.create_frame('Please Wait', 400, 400, 400, 100)
        xpos, ypos, wd, ht = 30, 10, 250, 30
        self.create_multiLabel(wait_frame, final_output, xpos, ypos, wd, ht)
    #==================================================================================================   
    def create_frame_win(self, text, xpos, ypos, wd, ht , frame_format):
        output_frame = tk.Label(win, text = text)
        output_frame.place(x = xpos, y = ypos, width = wd, height = ht)
        output_frame.config(frame_format)
        return output_frame
    #==================================================================================================
    def create_frame(self, text, xpos, ypos, wd, ht , color = "#ECE6F9"):
        output_frame = tk.LabelFrame(win, text = text, bg = color, font= ('Calibri 14 bold'), bd= 5)
        output_frame.place(x = xpos, y = ypos, width = wd, height = ht)
        if text != 'Select Option':
            frames.append(output_frame)
        return output_frame
    #==================================================================================================
    def create_multiLabel(self, frame_name, label_list, xpos, ypos, wd, ht, incr = 0):

        if incr == 0:
            incr = self.line_dist

        for idx, label in enumerate(label_list):
            Curr_label = tk.Label(frame_name, text = label)
            Curr_label.place(x = xpos, y = ypos + idx*incr)
            Curr_label.config(self.label_format)
    #==================================================================================================            
    def create_multiCombo(self, label_list, xpos, ypos):
        # Segment Combo box
        seg_combo = ttk.Combobox(win, width=22, value=label_list, font=myfont, state='readonly')
        seg_combo.current(0)
        seg_combo.place(x = xpos, y = ypos)
        # bind the combobox
        #seg_combo.bind("<<ComboboxSelected>>", selection)
        return seg_combo
    #==================================================================================================
    def StringVar_dicty(self, label_list):

        string_vars = [tk.StringVar() for _ in range(len(label_list))]
        basic_data = dict(zip(label_list, string_vars))
        return basic_data      
    #==================================================================================================
    def create_display_modify(self, frame_name, label_list, default_values, xpos, ypos, wd, ht, x_offset, disable_entries =[]):

        basic_data = self.StringVar_dicty(label_list)
        self.create_multiLabel(frame_name, label_list, xpos, ypos, wd, ht)

        for idx, (key, value) in enumerate(basic_data.items()):

            cur_entrybox = 'Entry' + key
            if key in disable_entries:
                cur_entrybox = ttk.Entry(frame_name, width = 14, textvariable = value, state = DISABLED, font = myfont)            
            else:
                cur_entrybox = ttk.Entry(frame_name, width = 14, textvariable = value, state = NORMAL, font = myfont)                

            basic_data[key].set(default_values[idx])
            cur_entrybox.place(x = xpos + x_offset, y = ypos + idx*self.line_dist, width = wd, height = ht)
        return basic_data
    #==================================================================================================               
    def material_update(self, frame_name, label_list, df, xpos, ypos, wd, ht, x_offset):

        basic_data = self.StringVar_dicty(label_list)
        self.create_multiLabel(frame_name, label_list, xpos, ypos, wd, ht)

        for idx, (key, value) in enumerate(basic_data.items()):

            component = [str(x).strip() for x in util.remove_nan(df[key].unique().tolist())]
            #print(component)
            comp = df_master[key].loc[df_master.index[0]].strip()
            #print(comp)
            Curr_combobox = 'Comb' + key
            Curr_combobox = ttk.Combobox(frame_name, width = 14, textvariable = value, font = myfont, state='readonly')
            Curr_combobox['values'] = component
            Curr_combobox.current(component.index(comp))
            Curr_combobox.place(x = xpos + x_offset, y = ypos + idx*self.line_dist, width = wd, height = ht)
        return basic_data
    #==================================================================================================
    def material_display(self, frame_name, label_list, component, xpos, ypos, wd, ht, x_offset):

        basic_data = self.StringVar_dicty(label_list)
        self.create_multiLabel(frame_name, label_list, xpos, ypos, wd, ht)

        for idx, (key, value) in enumerate(basic_data.items()):
           # print(component)
            #component = util.remove_nan(df[key].unique().tolist())
            Curr_combobox = 'Comb' + key
            Curr_combobox = ttk.Combobox(frame_name, width = 14, textvariable = value, font = myfont, state='readonly')
            Curr_combobox['values'] = component
            Curr_combobox.current(0)
            Curr_combobox.place(x = xpos + x_offset, y = ypos + idx*self.line_dist, width = wd, height = ht)
        return basic_data
    #==================================================================================================        
    def destroy_all_frames(self, frames):

        initialize.duckfoot = "Without Duckfoot"
        for frame in frames:
            frame.destroy()

        for button in buttons:
            button.destroy()

        for widget in win.winfo_children():
            if isinstance(widget, ttk.Combobox):
                widget.destroy()
######################################################################################################### 
class polyCurve:
    def __init__(self):
        pass
    #==================================================================================================    
    def solve(self, x, const_pump, const_sys):
        y1 = const_pump[0]*x**4 + const_pump[1]*x**3 + const_pump[2]*x**2 + const_pump[3]*x + const_pump[4] 
        y2 = const_sys[0]*x**4 + const_sys[1]*x**3 + const_sys[2]*x**2 + const_sys[3]*x + const_sys[4] 
        return y1 - y2
    #==================================================================================================
    def calculate_curve(self, x, const_pump):
        y1 = const_pump[0]*x**4 + const_pump[1]*x**3 + const_pump[2]*x**2 + const_pump[3]*x + const_pump[4]  
        return y1
    #==================================================================================================
    def calculate_poly_coef(self, x, y, deg_poly):
        poly_model = np.poly1d(np.polyfit(x, y, deg_poly))
        coef_poly = [poly_model[4], poly_model[3], poly_model[2], poly_model[1], poly_model[0]]
        return coef_poly
    #==================================================================================================        
    def find_curve_intersection(self, initialQ, maxQ, coef_1, coef_2):

        while ((maxQ - initialQ) >= 0.0001):
            midQ = (initialQ + maxQ) / 2
            if self.solve(midQ, coef_1, coef_2) == 0:
                break  
            if self.solve(midQ, coef_1, coef_2) * self.solve(initialQ, coef_1, coef_2) < 0:
                maxQ = midQ  
            else:
                initialQ = midQ 
        return midQ
######################################################################################################### 
class otherUtil():
    def __inti__(self):
        pass
    #==================================================================================================    
    def remove_nan(self, oldlist):
        newlist = [x for x in oldlist if pd.isnull(x) == False]
        return newlist
    #==================================================================================================
    def convert_title_case_list(self, lst1):
        title_case_list = []
        for item in lst1:
            title_case_list.append(item.title())
        return title_case_list    
    #==================================================================================================
    def zero_fill(self, var, num):
        var = (num-len(var))*'0'+ var
        return var
    #==================================================================================================
    def count_decimal_digits(self, number):
        number_str = str(number)

        if '.' in number_str:
            # Find the index of the decimal point
            decimal_index = number_str.index('.')
            decimal_digits = len(number_str) - decimal_index - 1
            return decimal_digits
        else:
            return 0
    #==================================================================================================        
    def populate_cell(self, r, c, val, align):
        cell = worksheet.cell(row = r, column = c)
        cell.value = val

        if c in align:
            cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        else:           
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    #==================================================================================================            
    def populate_merged_cell(self, r, beg, end, val):
        start_cell = beg + str(r)
        end_cell = end + str(r)
        cell_range = start_cell + ':' + end_cell
        worksheet.merge_cells(cell_range)
        worksheet[start_cell] = val
    #==================================================================================================        
    def increase_font_size(style_name, font_size):
        style = ttk.Style()
        font = style.lookup(style_name, 'font')
        if font:
            font_actual = font.split()
            font_actual[-1] = str(font_size)
            new_font = " ".join(font_actual)
            style.configure(style_name, font=new_font)
################################################################################################################
class Pump(polyCurve):
    def __init__(self, flow_rates, heads, efficiencies):
        self.flow_rates = flow_rates  # List of flow rates (Q) in m^3/s
        self.heads = heads  # List of corresponding heads (H) in meters
        self.efficiencies = efficiencies  # List of corresponding efficiencies
    #==================================================================================================
    def get_efficiency(self, flow_rate):

        return np.interp(flow_rate, self.flow_rates, self.efficiencies)
    #==================================================================================================
    def select_pump(self, desired_flow_rate, desired_head):
        best_pump = []
        best_efficiency = 0.0

        higher_head = (1+higher_margin/100)*desired_head
        lower_head = (1-lower_margin/100)*desired_head
        lower_head = 0 if lower_head < 0 else lower_head
        higher_flow = (1+higher_margin/100)*desired_flow_rate
        lower_flow = (1-lower_margin/100)*desired_flow_rate
        lower_flow = 0 if lower_flow < 0 else lower_flow

        for i in range(len(self.flow_rates)):
            if self.heads[i] >= lower_head and self.flow_rates[i] >= lower_flow:
                if self.heads[i] <= higher_head and self.flow_rates[i] <= higher_flow:
                    efficiency = self.get_efficiency(self.flow_rates[i])
                    best_pump.append(i)
        return best_pump
    #==================================================================================================    
    def calculate_trim(self, duty_Q, duty_H, df_master, coef_pump, max_flow):

        global std_dia
        factor = 1.1
        x = np. array([duty_Q, factor*duty_Q])
        y = np. array([ duty_H, factor**2*duty_H ])
        slope, intercept = np.polyfit(x, y, 1)
        coef_line = [0, 0, 0, slope, intercept]

        intersectQ = self.find_curve_intersection(0, max_flow, coef_pump, coef_line)
        operating_head = self.calculate_curve(intersectQ, coef_pump)
        operating_flow = intersectQ

        std_dia = float(df_master['Impeller Dia'].loc[df_master.index[0]])  
        min_dia = float(df_master['Impeller Dia_Min'].loc[df_master.index[0]])  
        imp_dia = max((duty_H/operating_head)**0.5, (duty_Q/operating_flow))*std_dia
        return imp_dia, std_dia, min_dia
    #==================================================================================================        
    def trim_curve(self, duty_Q, duty_H, df_trim, trim_factor):

        global coef_QH_trim, coef_PQ_trim

        df_trim['Q'] = df_trim['Q'].apply(lambda x: x*trim_factor)
        df_trim['H'] = df_trim['H'].apply(lambda x: x*trim_factor**2)
        df_trim['P'] = df_trim['P'].apply(lambda x: x*trim_factor**3)
        df_trim['E'] = round(df_trim['H'] * df_trim['Q'] / (effy_fac * df_trim['P'])*100,1)

        coef_HQ_trim = self.calculate_poly_coef(df_trim.Q, df_trim.H, 3)
        coef_QH_trim = self.calculate_poly_coef(df_trim.H, df_trim.Q, 3)
        coef_PQ_trim = self.calculate_poly_coef(df_trim.Q, df_trim.P, 2)

        H_duty = self.calculate_curve(duty_Q, coef_HQ_trim)
        P_duty = self.calculate_curve(duty_Q, coef_PQ_trim) 
        H_shut = self.calculate_curve(0, coef_HQ_trim)
        effy_duty = duty_Q * duty_H / (effy_fac * P_duty)

        return df_trim, H_duty, P_duty, H_shut, effy_duty
    #==================================================================================================    
    def calculate_dutyParms(self, selected_model):
        global df_trim

        #print(selected_model)
        duty_Q = desired_flow_rate
        duty_H = desired_head

        df_master = master_df[master_df['Pump Model'] == selected_model]
        df_perform = perform_df[perform_df['Pump Model'] == selected_model]
        #print(df_master, df_perform)

        coef_pump = self.calculate_poly_coef(df_perform.Q, df_perform.H, 4)
        coef_power = self.calculate_poly_coef(df_perform.Q, df_perform.P, 4)
        max_flow = int(round(df_perform['Q'].max(),0))

        imp_dia, std_dia, min_dia,  = self.calculate_trim(duty_Q, duty_H, df_master, coef_pump, max_flow)
        trim_factor = imp_dia / std_dia
        df_trim, H_duty, P_duty, H_shut, effy_duty = self.trim_curve(duty_Q, duty_H, df_perform, trim_factor)

        motor_effy = float(df_master['Motor Efficiency At Duty Point'].tolist()[0])
        pump_effy = effy_duty / motor_effy
        P_motor = P_duty / motor_effy

        P_max = round(df_trim['P'].max(),1)
        H_min = round(df_trim['H'].min(),1)
        Q_max = round(df_trim['Q'].max(),0)
        E_max = round(df_trim['E'].max(),1)  

        update_dicty = {'Impeller Dia' : round(imp_dia,1), 'Pump Input At Duty Point' : round(P_duty,2), 
                   'Pump Efficiency At Duty Point' : round(pump_effy,4), 
                    'Input Power At Duty Point' : round(P_motor,2)}

        for key, value in update_dicty.items():
             df_master[key] = value

        #print(P_duty, effy_duty, motor_effy, pump_effy, P_motor)
        #print(std_dia, imp_dia, min_dia, P_duty, effy_duty, P_max, Q_max, E_max, H_min, H_shut)
        return std_dia, imp_dia, min_dia, P_duty, effy_duty, P_max, Q_max, E_max, H_min, H_shut
####################################################################################################
def select_flow_unit():
    global flow_combo
    data_label = ['Flow Unit : ']

    for i in range(len(data_label)):
        Curr_label = ttk.Label(main_frame, text = data_label[i], font= ('Calibri 14 bold'))
        Curr_label.place(x = 10, y = 110)
    flow_list = ['Select unit of Flow','LPM', 'M3/hr']
    # Segment Combo box
    flow_combo = ttk.Combobox(win, width=20, value = flow_list, font=myfont, state='readonly')
    flow_combo.current(0)
    flow_combo.place(x = 200, y = 280)
    # bind the combobox
    flow_combo.bind("<<ComboboxSelected>>", select_flow)
####################################################################################################
def select_flow(e):
    global flow_unit, flow_fac, effy_fac, repl_keysList

    flow_unit = flow_combo.get() 
    if flow_unit == 'M3/hr':
        flow_fac, effy_fac, repl_keysList = 0.06, 367, flow_unit
    elif flow_unit == 'LPM':
        flow_fac, effy_fac, repl_keysList = 1, 6120, flow_unit
    enquiry_details()
#########################################################################################
def enquiry_details():
    global cust_var, proj_var, enq_var, enq_btn, enq_data

    cust_frame = pump_win.create_frame('Details', 580, 150, 450, 200)
    frames.append(cust_frame)

    xpos, ypos, wd, ht, x_offset = 10, 20, 150, 30, 200
    data_label = ['Customer', 'Project', 'Enquiry No.']
    default_values = [' ', ' ', ' ']
    enq_data = pump_win.create_display_modify(cust_frame, data_label, default_values, xpos, ypos, wd, ht, x_offset)

    enq_btn = ttk.Button(win, text = 'Proceed',style = 'my.TButton', command = submit_enq)
    enq_btn.place(x = 930, y = 310, width = 90, height = 35)
    buttons.append(enq_btn)

def submit_enq():
    global cust_name, proj_name, enq_no

    cust_name = enq_data['Customer'].get()
    proj_name = enq_data['Project'].get()
    enq_no = enq_data['Enquiry No.'].get()

    if selected_option == 'Model':
        select_model.prepare_model()
    else:
        select_model.moc_details()
#######################################################################################################
########################################### Create Excel output  ######################################
#######################################################################################################
import time as tm   # <-- alias to avoid conflicts

class ExcelToPDF:
    def __init__(self):
        self.excel = None
        self._start_excel()

    def _start_excel(self):
        try:
            try:
                self.excel = win32com.client.GetActiveObject("Excel.Application")
            except:
                self.excel = win32com.client.DispatchEx("Excel.Application")

            tm.sleep(0.5)

            self.excel.Visible = False
            self.excel.DisplayAlerts = False
            self.excel.ScreenUpdating = False
            self.excel.EnableEvents = False

            # Skip Calculation setting for stability

        except Exception as e:
            print(f"Failed to start Excel: {e}")
    #==================================================================================================
    def cm_to_points(self, cm):
        return cm * 72 / 2.54
    #==================================================================================================
    def get_auto_page_break_rows(self, sheet):
        rows = []

        try:
            # 🔥 Force Excel to calculate page breaks
            sheet.Activate()
            sheet.Application.ActiveWindow.View = 2  # 2 = xlPageBreakPreview

            # Now Excel populates HPageBreaks
            for pb in sheet.HPageBreaks:
                rows.append(pb.Location.Row)

            # Optional: switch back to normal view
            sheet.Application.ActiveWindow.View = 1  # xlNormalView

        except Exception as e:
            print("Error:", e)

        return rows
    #==================================================================================================
    def convert(self, excel_path, pdf_path, break_rows, end_row):
        wb = None
        try:
            wb = self.excel.Workbooks.Open(
                excel_path,
                UpdateLinks=False,
                ReadOnly=True
            )

            for sheet in wb.Worksheets:

                # --- Paper & Orientation ---
                sheet.PageSetup.PaperSize = 9   # A4
                sheet.PageSetup.Orientation = 1  # 1 = Portrait

                # Insert page breaks HERE
                sheet.ResetAllPageBreaks()

                # Get real last row & column
                last_row = sheet.Cells(sheet.Rows.Count, 1).End(-4162).Row
                #last_col = sheet.Cells(1, sheet.Columns.Count).End(-4159).Column

                # Set print area
                sheet.PageSetup.PrintArea = sheet.Range(
                    sheet.Cells(1, 1),
                    sheet.Cells(last_row)
                    #sheet.Cells(last_row, last_col)
                ).Address

                # Add page breaks
                for r in break_rows:
                    if r < last_row:
                        sheet.HPageBreaks.Add(Before=sheet.Cells(r, 1))

                # --- Margins (cm → points) ---
                sheet.PageSetup.LeftMargin   = self.cm_to_points(0.5)
                sheet.PageSetup.RightMargin  = self.cm_to_points(0.5)
                sheet.PageSetup.TopMargin    = self.cm_to_points(0.6)
                sheet.PageSetup.BottomMargin = self.cm_to_points(0.6)

                sheet.PageSetup.HeaderMargin = self.cm_to_points(0.5)
                sheet.PageSetup.FooterMargin = self.cm_to_points(0.5)

                # --- IMPORTANT: keep original layout scale ---
                sheet.PageSetup.Zoom = 95
                sheet.PageSetup.FitToPagesWide = False
                sheet.PageSetup.FitToPagesTall = False

                # --- Clear any wrong print area ---
                end_col_letter = "I"
                print_range = f"A1:{end_col_letter}{end_row}"
                sheet.PageSetup.PrintArea = print_range

            wb.ExportAsFixedFormat(0, pdf_path)

        except Exception as e:
            print(f"Error converting {excel_path}: {e}")

        finally:
            if wb:
                wb.Close(False)
    #==================================================================================================
    def close(self):
        try:
            if self.excel:
                self.excel.Quit()
        except Exception as e:
            print(f"Error closing Excel: {e}")
#######################################################################################################
class ExcelUtil():

    def __init__(self):
        pass
    #==================================================================================================        
    def delete_folder_and_contents(self, folder_path):
        """Delete the entire folder and its contents."""
        if os.path.exists(folder_path):
            try:
                shutil.rmtree(folder_path)  # Delete the folder and all of its contents
                print(f"Folder {folder_path} and all its contents have been deleted.")
            except Exception as e:
                print(f"Error deleting {folder_path}: {e}")
        else:
            print(f"Folder {folder_path} does not exist.")
    #==================================================================================================    
    def close_open_excel_files(self):
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            if excel.Workbooks.Count > 0:
                for wb in excel.Workbooks:
                    wb.Close(False)
            else:
                pass
            excel.Quit()
        except Exception as e:
            print(f"Error while closing Excel files: {e}")
    #==================================================================================================            
    def excel_to_pdf(self, excel_path, pdf_path):
        try:
            #self.close_open_excel_files()
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False  # Run Excel in the background
            wb = excel.Workbooks.Open(excel_path)
            wb.ExportAsFixedFormat(0, pdf_path)
            wb.Close(False)
            excel.Quit()

        except Exception as e:
            print(f"Error: {e}")
    #==================================================================================================    
    def create_2_levels_pdffolders(self, parent, level10, level21):
        # Define subfolders for excel and pdf files
        reports_folder = os.path.join(os.getcwd(), parent)  # Get current working directory and append "reports"
        level10_folder = os.path.join(reports_folder, f'{level10}')
        level21_folder = os.path.join(level10_folder, level21)
        #level22_folder = os.path.join(level10_folder, level22)

        #self.delete_folder_and_contents(level10_folder)
        #self.delete_folder_and_contents(level21_folder)
        #self.delete_folder_and_contents(level22_folder)

        # Create subfolders if they don't exist
        os.makedirs(level10_folder, exist_ok=True)
        os.makedirs(level21_folder, exist_ok=True)
        #os.makedirs(level22_folder, exist_ok=True)

        return level21_folder
    #==================================================================================================    
    def create_2_levels_subfolders(self, parent, level10, level21, level22):
        # Define subfolders for excel and pdf files
        reports_folder = os.path.join(os.getcwd(), parent)  # Get current working directory and append "reports"
        level10_folder = os.path.join(reports_folder, f'{level10}')
        level21_folder = os.path.join(level10_folder, level21)
        level22_folder = os.path.join(level10_folder, level22)

        #self.delete_folder_and_contents(level10_folder)
        #self.delete_folder_and_contents(level21_folder)
        #self.delete_folder_and_contents(level22_folder)

        # Create subfolders if they don't exist
        os.makedirs(level10_folder, exist_ok=True)
        os.makedirs(level21_folder, exist_ok=True)
        os.makedirs(level22_folder, exist_ok=True)

        return level21_folder, level22_folder
    #==================================================================================================
    def close_all_excel_instances(self):
        """Closes all running instances of Microsoft Excel."""
        for process in psutil.process_iter(attrs=['pid', 'name']):
            if process.info['name'] and 'EXCEL.EXE' in process.info['name']:
                try:
                    os.kill(process.info['pid'], 9)  # Forcefully terminate the process
                    print(f"Closed Excel process with PID: {process.info['pid']}")
                except Exception as e:
                    print(f"Error closing Excel process {process.info['pid']}: {e}")
##########################################################################################################  
# class ExcelGenerator(ExcelUtil):

#     # ── Class-level constants (built once, not per instance) ──────────────
#     VER_CODE  = ['STD', 'SS1', 'SS2', 'SS3', 'SS4', 'DS1', 'DS2', 'DS3', 'DS4', 'SD1', 'SD2']
#     VOLT_CODE = [415, 380, 460, 550, 660, 230, 1000]

#     # ── Column definitions ─────────────────────────────────────────────────
#     REQUIRED_COLS = [
#         'Pump Model', 'Motor Rating', 'Capacity', 'Head',
#         'Pump Efficiency At Duty Point', 'Outlet', 'Frequency',
#         'Rated Voltage', 'Max Solid Size Handling', 'Speed',
#         'Pump Input At Duty Point', 'No Of Stage', 'Impeller Dia',
#         'Impeller Dia_Max', 'Impeller Dia_Min', 'Impeller Type',
#         'Ref. No.', 'Rev.'
#     ]

#     # ──────────────────────────────────────────────────────────────────────
#     def __init__(self, df_perform):
#         self.df_perform  = df_perform.reset_index(drop=True)
#         self.image_wd    = 340
#         self.image_ht    = 700
#         self.logo_ht     = 62

#         self.df_temp = pd.read_excel('temp/df_temp.xlsx')

#         missing_cols = [c for c in self.REQUIRED_COLS if c not in self.df_temp.columns]
#         if missing_cols:
#             raise ValueError(f"Missing required columns in df_temp: {missing_cols}")

#         self.df_header = self.df_temp[self.REQUIRED_COLS]
#         self.max_dia   = self.df_temp.at[0, 'Impeller Dia_Max']
#         self.min_dia   = self.df_temp.at[0, 'Impeller Dia_Min']

#         # Choose template based on duckfoot / impeller diameter
#         if initialize.duckfoot == 'With Duckfoot':
#             self.break_rows    = initialize.break_rows_1
#             self.end_row       = initialize.end_row_1
#             self.template_file = initialize.template_file_1
#         else:
#             self.break_rows    = initialize.break_rows_2
#             self.end_row       = initialize.end_row_2
#             self.template_file = initialize.template_file_2_1
#             if self.max_dia == self.min_dia:
#                 self.template_file = initialize.template_file_2_2

#         format_file      = os.path.join(data_path, self.template_file)
#         self.workbook    = openpyxl.load_workbook(format_file)
#         self.worksheet   = self.workbook['Output']

#         # Build merged-range cache once at init
#         self._merge_cache: dict[str, str] = {}
#         self._rebuild_merge_cache()

#     # ══════════════════════════════════════════════════════════════════════
#     #  Merge-range cache helpers
#     # ══════════════════════════════════════════════════════════════════════

#     def _rebuild_merge_cache(self):
#         """Map every cell coordinate -> its merged-range string."""
#         self._merge_cache = {}
#         for mr in self.worksheet.merged_cells.ranges:
#             range_str = str(mr)
#             for row, col in mr.cells:
#                 coord = f"{chr(64 + col)}{row}"
#                 self._merge_cache[coord] = range_str

#     # ══════════════════════════════════════════════════════════════════════
#     #  Low-level cell writers
#     # ══════════════════════════════════════════════════════════════════════

#     def populate_cell(self, r, c, val, left_align_columns=None):
#         if left_align_columns is None:
#             left_align_columns = []
#         cell           = self.worksheet.cell(row=r, column=c)
#         cell.value     = val
#         cell.alignment = Alignment(
#             horizontal='left' if c in left_align_columns else 'center',
#             vertical='center',
#             wrap_text=True
#         )

#     def populate_merged_cell(self, r, beg, end, val, alignment=None):
#         start_cell = f'{beg}{r}'
#         end_cell   = f'{end}{r}'
#         self.worksheet.merge_cells(f'{start_cell}:{end_cell}')
#         cell           = self.worksheet[start_cell]
#         cell.value     = val
#         cell.alignment = alignment or Alignment(
#             horizontal='center', vertical='center', wrap_text=True
#         )

#     # ══════════════════════════════════════════════════════════════════════
#     #  Image helpers
#     # ══════════════════════════════════════════════════════════════════════

#     def logo_dppl(self, brand_image, loc_logo):
#         logo        = openpyxl.drawing.image.Image(data_path + brand_image)
#         h, w        = logo.height, logo.width
#         scale       = self.logo_ht / h
#         logo.height = h * scale
#         logo.width  = w * scale
#         self.worksheet.add_image(logo, loc_logo)

#     def insert_image(self, image_path, ga_image, brand_image,
#                      loc_logo, loc_image, image_ht, image_wd, max_height):
#         self.logo_dppl(brand_image, loc_logo)
#         image         = openpyxl.drawing.image.Image(os.path.join(image_path, ga_image))
#         h, w          = image.height, image.width
#         scale         = min(image_wd / w, image_ht / h)
#         resized_h     = min(h * scale, max_height)
#         image.height  = resized_h
#         image.width   = resized_h * (w / h)
#         self.worksheet.add_image(image, loc_image)

#     # ══════════════════════════════════════════════════════════════════════
#     #  Core write method (with O(n) merge lookup via cache)
#     # ══════════════════════════════════════════════════════════════════════

#     def write_to_cells(self, df_data, st_cells, st_values, df_cells, df_values):
#         static_mapping = dict(zip(st_cells, st_values))
#         df_mapping     = dict(zip(df_cells, df_values))
#         all_cells      = list(static_mapping) + list(df_mapping)

#         # Collect ranges to unmerge using the cache (O(n), not O(n*m))
#         ranges_to_unmerge = {}
#         for cell_addr in all_cells:
#             coord = (
#                 self.worksheet[cell_addr].coordinate
#                 if isinstance(cell_addr, str)
#                 else cell_addr
#             )
#             if coord in self._merge_cache:
#                 ranges_to_unmerge[self._merge_cache[coord]] = True

#         for rng in ranges_to_unmerge:
#             self.worksheet.unmerge_cells(rng)

#         success_count = 0

#         # Write static values
#         for cell_addr, value in static_mapping.items():
#             try:
#                 self.worksheet[cell_addr] = value
#                 success_count += 1
#             except Exception as e:
#                 print(f"Error writing to {cell_addr}: {e}")

#         # Write DataFrame / Series values
#         if df_data is not None and not getattr(df_data, 'empty', False):
#             if isinstance(df_data, pd.DataFrame):
#                 row = df_data.iloc[0]
#             elif isinstance(df_data, pd.Series):
#                 row = df_data
#             else:
#                 row = df_data

#             for cell_addr, col_name in df_mapping.items():
#                 try:
#                     value = row.get(col_name, '') if isinstance(row, pd.Series) else row
#                     self.worksheet[cell_addr] = value
#                     success_count += 1
#                 except Exception as e:
#                     print(f"Error writing to {cell_addr}: {e}")

#         # Re-merge and refresh cache
#         for rng in ranges_to_unmerge:
#             try:
#                 self.worksheet.merge_cells(rng)
#             except Exception as e:
#                 print(f"Error re-merging {rng}: {e}")

#         self._rebuild_merge_cache()
#         return success_count

#     # ══════════════════════════════════════════════════════════════════════
#     #  create_excel — orchestrator only; delegates to private methods
#     # ══════════════════════════════════════════════════════════════════════

#     def create_excel(self, volt, vers):
#         """
#         Build the Excel report and return (excel_file_path, pdf_file_path).
#         UI handling is the responsibility of the caller.
#         """
#         doc_no = self._build_doc_number(volt, vers)
#         self._write_header_section(volt, vers, doc_no)
#         self._write_performance_data()
#         self._write_technical_data()
#         excel_file, pdf_file = self._write_ga_drawing(volt, vers)
#         self._write_bom_data()
#         return self._finalize_and_save(volt, vers, excel_file, pdf_file)

#     # ══════════════════════════════════════════════════════════════════════
#     #  Private sub-methods
#     # ══════════════════════════════════════════════════════════════════════

#     def _build_doc_number(self, volt, vers):
#         """Return the formatted document number string."""
#         ref_no  = self.df_temp.at[0, 'Ref. No.']
#         in_vers = chr(self.VER_CODE.index(vers) + 65)
#         in_volt = str(self.VOLT_CODE.index(int(volt)) + 1)
#         ref_no  = ref_no[:1] + in_vers + ref_no[2:6] + in_volt

#         if selected_option == "Pump":
#             return (
#                 f'Doc. No. : {ref_no}'
#                 f'-{int(desired_head)}m'
#                 f'-{int(desired_flow_rate)}{flow_unit}'
#             )
#         return f'Doc. No. : {ref_no}-{vers}-{volt}-{int(float(self.df_temp.at[0, "Rev."])):02d}'

#     # ──────────────────────────────────────────────────────────────────────

#     def _write_header_section(self, volt, vers, doc_no):
#         """Populate the top header block (brand, model, doc number, etc.)."""
#         model_name = self.df_temp.at[0, 'Pump Model']

#         self.logo_dppl(brand_image, 'B1')

#         if selected_option != "Pump":
#             self.worksheet['H2'] = self.df_temp.at[0, 'Date']

#         df_row = master_df[master_df['Pump Model'] == product]
#         max_dia = df_row.iloc[0]['Impeller Dia_Max']

#         caution = (
#             f'This Document is a property of {brand_name} '
#             f'& is loaned under the express condition that it shall not be '
#             f'used to the detriment of the interests of {brand_name}'
#         )

#         st_cells = ['C1', 'C7', 'H1', 'L4', 'C9', 'L1',
#                     'N3', 'R3', 'W3', 'B53', 'B99']
#         st_values = [
#             brand_name, model_name, doc_no, f'Flow {flow_unit}',
#             flow_unit, effy_fac,
#             self.max_dia, self.min_dia, max_dia,
#             f'3. {caution}', f'2. {caution}'
#         ]

#         df_cells  = ['D8', 'D9', 'D10', 'D12', 'I7', 'I8', 'I9', 'I10', 'I12']
#         df_values = [
#             'Motor Rating', 'Capacity', 'Head', 'Outlet',
#             'Frequency', 'Rated Voltage', 'Max Solid Size Handling',
#             'Speed', 'No Of Stage'
#         ]

#         self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, df_values)

#         # Customer / project (may not exist in scope)
#         self.worksheet['C4'] = locals().get('cust_name', ' ')
#         self.worksheet['C5'] = locals().get('proj_name', ' ')

#     # ──────────────────────────────────────────────────────────────────────

#     def _write_performance_data(self):
#         """Write scaled Q/H/P performance curve data."""
#         df1  = self.df_perform[['Q', 'H', 'P']].reset_index(drop=True)
#         cols = ['U', 'V', 'W']

#         for i, df_per in df1.iterrows():
#             df_cells = [f"{col}{5 + i}" for col in cols]
#             self.write_to_cells(df_per, [], [], df_cells, ['Q', 'H', 'P'])

#     # ──────────────────────────────────────────────────────────────────────

#     def _write_technical_data(self):
#         """Populate the Technical Data Sheet section."""
#         data2 = [
#             'Direction Of Rotation', 'Impeller Type', 'Motor Type',
#             'Rated Current', 'Motor Efficiency At Duty Point',
#             'Starting Current', 'Starting Torque', 'Class Of Insulation',
#             'Type Of Protection', 'Method Of Starting', 'Size Of Cable',
#             'Casing_Diffuser_Bowl', 'Impeller', 'Shaft',
#             'Mechanical Seal Pump', 'Mechanical Seal Motor', 'Fasteners'
#         ]
#         rows_to_print = [71, 73, 75, 79, 82, 83, 84, 85, 86, 87, 88, 91, 92, 93, 94, 95, 96]
#         df_cells      = [f"G{r}" for r in rows_to_print]

#         st_cells  = ['C55']
#         st_values = [brand_name]

#         # Clear stale values in one pass
#         for cell in df_cells + st_cells + ['C91']:
#             self.worksheet[cell] = None

#         self.logo_dppl(brand_image, 'B55')

#         if brand == 'DSN':
#             self.worksheet['G62'] = brand

#         self.df_temp.to_excel('temp/df_temp.xlsx')
#         self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, data2)

#         self.worksheet['C91'] = self.df_temp.at[0, 'Casing / Bowl /Diffuser']

#     # ──────────────────────────────────────────────────────────────────────

#     def _write_ga_drawing(self, volt, vers):
#         """Insert GA / CS images and populate dimensional data. Returns (excel_path, pdf_path)."""
#         data = [
#             'Ga_Image', 'Cs_Image', 'Pump Model', '(Hp/Kw)', 'Outlet',
#             'Minimum Submergence Req.', 'Height Of Pump Set',
#             'Max. Outer Diameter / Length', 'Max. Outer Diameter / Width',
#             'Pump Center To Pump Outlet', 'Weight Of Pump Set',
#             'Wt_SS1', 'Wt_SS2', 'Wt_SS3', 'Wt_DS1'
#         ]
#         data_gra = [
#             'Ga_Image_Dfb', 'Cs_Image', 'Pump Model', '(Hp/Kw)', 'Outlet',
#             'Minimum Submergence Req. (S) With Fastout', 'Height Of Pump Set',
#             'Max. Outer Diameter / Length', 'Max. Outer Diameter / Width',
#             'Pump Center To Pump Outlet', 'Weight Of Pump Set',
#             'Dimension (F1) Pump Center To Guide Pipe Center',
#             'Dimension (F2) Maximum Width Pump+Fastout',
#             'Dimension (F3) Height Of Fastout',
#             'Dimension (F4Xf5) Crs Front View',
#             'Dimension (F6)', 'Dimension (F7)', 'Dimension (F8)',
#             'Foundation Bolt Size & Qty. Duck Foot',
#             'Foundation Bolt Size & Qty. Support Plate',
#             'Wt_SS1', 'Wt_SS2', 'Wt_SS3', 'Wt_DS1'
#         ]

#         # Resolve product reference and image path
#         if brand == 'DSN':
#             product_ref = dsn_dppl_prod[product]
#             image_path  = f'IMAGES/{dsn_dppl_dict[product]}/'
#         else:
#             product_ref = product
#             image_path  = f'IMAGES/{dppl_dict[product]}/'

#         df     = image_df[image_df['Pump Model'] == product_ref]
#         outlet = int(df['Outlet'].tolist()[0])
#         df.to_excel('temp/df_ga.xlsx')

#         # Flange detail (non-duckfoot only)
#         if initialize.duckfoot != 'With Duckfoot':
#             cell           = self.worksheet['H117']
#             cell.value     = df['Flange Detail'].tolist()[0]
#             cell.alignment = Alignment(wrap_text=True, horizontal='left', vertical='top')

#         # Resolve image filenames
#         if int(volt) in [415, 230]:
#             ga_image     = df['Ga_Image'].tolist()[0]
#             cs_image     = df['Cs_Image'].tolist()[0]
#             ga_image_dfb = df['Ga_Image_Dfb'].tolist()[0]
#         else:
#             ga_image     = df['E_Ga_Image'].tolist()[0]
#             cs_image     = df['E_Cs_Image'].tolist()[0]
#             ga_image_dfb = df['Ga_Image_Dfb'].tolist()[0]

#         ga_image     = f'{ga_image}.jpg'
#         cs_image     = f'{cs_image}.jpg'
#         ga_image_dfb = f'{ga_image_dfb}.jpg'

#         # Weight lookup
#         weight_pump = (
#             df['Weight Of Pump Set'].tolist()[0]
#             if vers == 'STD'
#             else df[f'Wt_{vers}'.title()].tolist()[0]
#         )

#         if initialize.duckfoot == 'With Duckfoot':
#             st_cells  = ['C101', 'C150', 'C191', 'H115']
#             st_values = [brand_name, brand_name, brand_name, weight_pump]
#             self.logo_dppl(brand_image, 'B101')
#             self.insert_image(image_path, ga_image_dfb, brand_image, 'B150', 'B157',
#                               image_ht=1400, image_wd=1200, max_height=800)
#             self.insert_image(image_path, cs_image, brand_image, 'B191', 'B199',
#                               image_ht=650, image_wd=330, max_height=750)
#             rows_to_print = [110, 111, 112, 113, 114, 115, 118, 119, 120,
#                              121, 122, 123, 124, 126, 127]
#             active_data   = data_gra
#         else:
#             st_cells  = ['C101', 'C125', 'H115']
#             st_values = [brand_name, brand_name, weight_pump]
#             self.insert_image(image_path, ga_image, brand_image, 'B101', 'B117',
#                               image_ht=850, image_wd=350, max_height=750)
#             self.insert_image(image_path, cs_image, brand_image, 'B125', 'B133',
#                               image_ht=650, image_wd=330, max_height=750)
#             rows_to_print = [110, 111, 112, 113, 114]
#             active_data   = data

#         df_cells = [f"H{r}" for r in rows_to_print]
#         self.write_to_cells(df, st_cells, st_values, df_cells, active_data[5:])

#         # Flange table (duckfoot only)
#         if initialize.duckfoot == 'With Duckfoot':
#             df_flange    = flange_df[flange_df['NB'] == outlet]
#             flange_rows  = [129, 130, 131, 132, 133, 134, 135]
#             flange_cells = [f"H{r}" for r in flange_rows]
#             data_flange  = [
#                 'Standard', 'NB', 'OD of Flange', 'Bolt Circle Dia. (BCD)',
#                 'N No. of Bolts', 'Bolt Hole Dia. ', 'M Bolt Size'
#             ]
#             self.write_to_cells(df_flange, [], [], flange_cells, data_flange)

#         # Build file paths and return them
#         suffix    = '_With_Duckfoot' if initialize.duckfoot == 'With Duckfoot' else ''
#         safe_name = f'{product} {vers}_{volt}_Volts{suffix}'.replace(' ', '_').replace('/', '_')
#         return f'{safe_name}.xlsx', f'{safe_name}.pdf'

#     # ──────────────────────────────────────────────────────────────────────

#     def _write_bom_data(self):
#         """Write cross-section Bill of Materials rows."""
#         df_cs = pd.read_excel('temp/df_cs.xlsx')
#         start_row = 199 if self.template_file == 'Template_Double_Dia_6_GRA.xlsx' else 133
#         cols      = ['F', 'G', 'I']

#         for i, df1 in df_cs.iterrows():
#             df_cells = [f"{col}{start_row + i}" for col in cols]
#             self.write_to_cells(df1, [], [], df_cells, df_cs.columns.tolist())

#     # ──────────────────────────────────────────────────────────────────────

#     def _finalize_and_save(self, volt, vers, excel_filename, pdf_filename):
#         """Save workbook, convert to PDF if needed, copy output file. Returns (excel_path, pdf_path)."""
#         suffix = '_With_Duckfoot' if initialize.duckfoot == 'With Duckfoot' else ''

#         if selected_option == "Pump":
#             excel_folder = pdf_folder = 'Reports'
#         else:
#             excel_volt_files = f'Excel_Files_{volt}_Volt_{vers}{suffix}'
#             pdf_volt_files   = f'PDF_Files_{volt}_Volt_{vers}{suffix}'
#             excel_folder, pdf_folder = self.create_2_levels_subfolders(
#                 'reports', initialize.series, excel_volt_files, pdf_volt_files
#             )

#         excel_path = os.path.join(excel_folder, excel_filename)
#         pdf_path   = os.path.join(pdf_folder, pdf_filename)

#         self.workbook.save(excel_path)

#         if selected_option == 'Series':
#             excel_pdf.convert(excel_path, pdf_path, self.break_rows, self.end_row)

#         self.output_file = 'CURVE_FINAL.xlsx'
#         shutil.copyfile(excel_path, self.output_file)

#         return excel_path, pdf_path

#     # ══════════════════════════════════════════════════════════════════════
#     #  Document open helper
#     # ══════════════════════════════════════════════════════════════════════

#     def open_document(self):
#         os.system(self.output_file)
#         basic_selection()


class ExcelGenerator(ExcelUtil):

    def __init__(self, df_perform):
        self.df_perform = df_perform
        self.df_perform = df_perform.reset_index(drop=True)
        self.image_wd = 340
        self.image_ht = 700
        self.logo_ht = 62

        self.df_temp = pd.read_excel('temp/df_temp.xlsx')
        # if selected_option == "Pump":
        #     self.df_temp['Capacity'] = int(float(selected_flow))

        self.cols = ['Pump Model', 'Motor Rating', 'Capacity', 'Head', 'Pump Efficiency At Duty Point', 
            'Outlet', 'Frequency', 'Rated Voltage', 'Max Solid Size Handling', 'Speed', 
            'Pump Input At Duty Point', 'No Of Stage', 'Impeller Dia', 'Impeller Dia_Max', 
            'Impeller Dia_Min', 'Impeller Type', 'Ref. No.', 'Rev.']

        missing_cols = [col for col in self.cols if col not in self.df_temp.columns]

        if missing_cols:
            raise ValueError(f"Missing required columns in df_temp: {missing_cols}")

        self.df_header = self.df_temp[self.cols]
        self.max_dia = self.df_temp.at[0, 'Impeller Dia_Max']
        self.min_dia = self.df_temp.at[0, 'Impeller Dia_Min']

        # Choose correct template based on impeller diameter
        if initialize.duckfoot == 'With Duckfoot': 
            self.break_rows = initialize.break_rows_1
            self.end_row = initialize.end_row_1
            self.template_file = initialize.template_file_1
        else:
            self.break_rows = initialize.break_rows_2
            self.end_row = initialize.end_row_2
            self.template_file = initialize.template_file_2_1
            if self.max_dia == self.min_dia:
                self.template_file = initialize.template_file_2_2

       # print(self.template_file, initialize.duckfoot)        
        format_file = os.path.join(data_path + self.template_file)

        # Load Excel template
        #self.close_all_excel_instances()
        self.workbook = openpyxl.load_workbook(format_file)
        self.worksheet = self.workbook['Output']
    #==================================================================================================
    def populate_cell(self, r, c, val, left_align_columns=None):

        if left_align_columns is None:
            left_align_columns = []

        cell = self.worksheet.cell(row=r, column=c)
        cell.value = val

        alignment = Alignment(
            horizontal='left' if c in left_align_columns else 'center',
            vertical='center',
            wrap_text=True
        )
        cell.alignment = alignment
    #==================================================================================================
    def populate_merged_cell(self, r, beg, end, val, alignment=None):

        start_cell = f'{beg}{r}'
        end_cell = f'{end}{r}'
        self.worksheet.merge_cells(f'{start_cell}:{end_cell}')

        cell = self.worksheet[start_cell]
        cell.value = val

        if alignment is None:
            alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        cell.alignment = alignment
    #==================================================================================================
    def logo_dppl(self, brand_image, loc_logo):

        logo_image = openpyxl.drawing.image.Image(data_path +brand_image)
        h, w = logo_image.height, logo_image.width
        aspect_ratio = w / h
        scale_factor = self.logo_ht / h
        resized_height = h * scale_factor
        logo_image.width, logo_image.height = resized_height * aspect_ratio, resized_height
        self.worksheet.add_image(logo_image, loc_logo)
    #==================================================================================================
    def insert_image(self, image_path, ga_image, brand_image, loc_logo, loc_image, image_ht, 
                     image_wd, max_height):

        self.logo_dppl(brand_image, loc_logo)
       # print(image_path, ga_image)
        image = openpyxl.drawing.image.Image(os.path.join(image_path, ga_image))
        h, w = image.height, image.width
        aspect_ratio = w / h
        scale_factor_ht = image_ht / h
        scale_factor_wd = image_wd / w
        scale_factor = min(scale_factor_wd, scale_factor_ht)
        resized_height = h * scale_factor
        if resized_height > max_height:
            resized_height = max_height
       # print(h,w,aspect_ratio,scale_factor_ht,scale_factor_wd,resized_height)
        image.width, image.height = resized_height * aspect_ratio, resized_height  
        self.worksheet.add_image(image, loc_image) 
    #==================================================================================================
    def write_to_cells(self, df_data, st_cells, st_values, df_cells, df_values):

        # Build mappings
        static_mapping = dict(zip(st_cells, st_values))
        df_mapping = dict(zip(df_cells, df_values))

        # Store original merged ranges
        original_merged_ranges = {}
        all_target_cells = list(static_mapping.keys()) + list(df_mapping.keys())

        # Unmerge any merged ranges that contain our target cells
        for cell_addr in all_target_cells:
            cell_obj = self.worksheet[cell_addr] if isinstance(cell_addr, str) else cell_addr
            for merged_range in list(self.worksheet.merged_cells.ranges):
                if cell_obj.coordinate in merged_range:
                    range_str = str(merged_range)
                    if range_str not in original_merged_ranges:
                        original_merged_ranges[range_str] = merged_range
                    self.worksheet.unmerge_cells(range_str)
                    break

        # Write values
        success_count = 0

        # Write static values
        for cell_addr, value in static_mapping.items():
            try:
                self.worksheet[cell_addr] = value
                success_count += 1
            except Exception as e:
                print(f"Error writing to {cell_addr}: {e}")

        # Write DataFrame/Series values
        if df_data is not None and not getattr(df_data, "empty", False):
            # Normalize: if DataFrame, pick first row; if Series, keep; else scalar
            if isinstance(df_data, pd.DataFrame):
                row = df_data.iloc[0]
            elif isinstance(df_data, pd.Series):
                row = df_data
            else:
                row = df_data  # scalar

            for cell_addr, col_name in df_mapping.items():

                try:
                    if isinstance(row, pd.Series):
                        value = row.get(col_name, "")
                    else:  # scalar
                        value = row
                    self.worksheet[cell_addr] = value
                    success_count += 1
                except Exception as e:
                    print(f"Error writing to {cell_addr}: {e}")

                #print(cell_addr, col_name, value)

        # Re-merge previously unmerged ranges
        for range_str, merged_range in original_merged_ranges.items():
            try:
                self.worksheet.merge_cells(range_str)
            except Exception as e:
                print(f"Error re-merging {range_str}: {e}")

        return success_count
    #==================================================================================================
    def create_excel(self, volt, vers):

        self.logo_dppl(brand_image, 'B1')
        ref_no = self.df_temp.at[0, 'Ref. No.']
        model_name = self.df_temp.at[0, 'Pump Model']
        rev_no = f'{int(float(self.df_temp.at[0, "Rev."])):02d}'

        ver_code = ['STD', 'SS1', 'SS2', 'SS3', 'SS4', 'DS1', 'DS2', 'DS3', 'DS4', 'SD1', 'SD2']
        volt_code = [415, 380, 460, 550, 660, 230, 1000]
        in_vers = chr(ver_code.index(vers)+65)
        in_volt = str(volt_code.index(int(volt))+1)
        ref_no = ref_no[:1]+in_vers+ref_no[2:6]+in_volt

        if selected_option == "Pump":
            doc_no = f'Doc. No. : {ref_no}-{str(int(desired_head))}m-{str(int(desired_flow_rate))}{flow_unit}'
        else:
            doc_no = f'Doc. No. : {ref_no}-{vers}-{volt}-{rev_no}'
            rev_date = self.df_temp.at[0, 'Date']
            self.worksheet['H2'] = rev_date

        df = master_df[master_df['Pump Model'] == product]    
        max_dia = df.iloc[0]['Impeller Dia_Max']

        caution_note = f'This Document is a property of {brand_name} '
        caution_note = caution_note + f'& is loaned under the express '
        caution_note = caution_note + f'condition that it shall not be used to the detriment of the '
        caution_note = caution_note + f'interests of {brand_name}'

        note_2 = f'2. {caution_note}'
        note_3 = f'3. {caution_note}'

        # Mapping for fixed/static values 
        st_cells = ['C1', 'C7', 'H1', 'L4', 'C9', 'L1', 'N3', 'R3', 'W3', 'B53', 'B99']#, 'H122', 'B173']
        st_values = [brand_name, model_name, doc_no, f'Flow {flow_unit}', flow_unit, effy_fac, 
        self.max_dia, self.min_dia, max_dia, note_3, note_2]#, note_3, note_2]

        # Mapping for DataFrame-driven values
        df_cells = ['D8', 'D9', 'D10', 'D12', 'I7', 'I8', 'I9', 'I10', 'I12']
        df_values = ['Motor Rating', 'Capacity', 'Head', 'Outlet', 
                      'Frequency', 'Rated Voltage', 'Max Solid Size Handling', 
                      'Speed', 'No Of Stage']

        self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, df_values)

        if selected_option in ['Series', 'Model']:
            self.worksheet['D11'] = df.iloc[0]['Pump Efficiency At Duty Point']
            self.worksheet['I11'] = df.iloc[0]['Pump Input At Duty Point']        

        # Populate customer and project name if available
        self.worksheet['C4'] = locals().get('cust_name', " ")
        self.worksheet['C5'] = locals().get('proj_name', " ")

        # Populate scaled performance data
        per_cols = ['Q', 'H', 'P']

        df1 = self.df_perform[per_cols]
        df1 = df1.reset_index(drop=True)

        row = 5
        cols = ['U', 'V', 'W']
        st_cells, st_values = [], []

        for i, df_per in df1.iterrows():
            df_cells = [f"{col}{row+i}" for col in cols]
            self.write_to_cells(df_per, st_cells, st_values, df_cells, per_cols)
        ##################################### Technical Data Sheet ##############################  
        data2 = ['Direction Of Rotation', 'Impeller Type', 'Motor Type', 'Rated Current', 
                'Motor Efficiency At Duty Point', 'Starting Current', 'Starting Torque', 
                 'Class Of Insulation', 'Type Of Protection', 'Method Of Starting', 
                 'Size Of Cable', 'Casing_Diffuser_Bowl', 'Impeller', 'Shaft', 
                 'Mechanical Seal Pump', 'Mechanical Seal Motor', 'Fasteners']

        self.logo_dppl(brand_image, 'B55')

        if brand == 'DSN':
            self.worksheet['G62'] = brand

        rows_to_print = [71,73,75,79, 82,83,84,85,86,87,88,91,92,93,94,95,96]
        df_cells = [f"G{row}" for row in rows_to_print]

        st_cells, st_values = ['C55'], [brand_name]

        # ✅ CLEAR OLD VALUES FIRST
        cells_to_clear = df_cells + st_cells + ['C91']
        for cell in cells_to_clear:
            self.worksheet[cell] = None

        self.df_temp.to_excel('temp/df_temp.xlsx')
        self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, data2)  
        casing_type = self.df_temp['Casing / Bowl /Diffuser'].tolist()[0] 
        self.worksheet['C91'] = casing_type
        ################################## GA Drawing ########################  
        qnty = 1
        data = ['Ga_Image', 'Cs_Image', 'Pump Model', '(Hp/Kw)', 'Outlet', 'Minimum Submergence Req.', 
                'Height Of Pump Set', 'Max. Outer Diameter / Length', 'Max. Outer Diameter / Width', 
                'Pump Center To Pump Outlet', 'Weight Of Pump Set', 'Wt_SS1', 'Wt_SS2', 'Wt_SS3', 'Wt_DS1']

        data_gra =     ['Ga_Image_Dfb', 'Cs_Image', 'Pump Model', '(Hp/Kw)', 'Outlet',
                        'Minimum Submergence Req. (S) With Fastout', 'Height Of Pump Set',
                       'Max. Outer Diameter / Length', 'Max. Outer Diameter / Width',
                       'Pump Center To Pump Outlet', 'Weight Of Pump Set',
                       'Dimension (F1) Pump Center To Guide Pipe Center',
                       'Dimension (F2) Maximum Width Pump+Fastout',
                       'Dimension (F3) Height Of Fastout', 'Dimension (F4Xf5) Crs Front View',
                       'Dimension (F6)', 'Dimension (F7)', 'Dimension (F8)',
                       'Foundation Bolt Size & Qty. Duck Foot',
                       'Foundation Bolt Size & Qty. Support Plate', 'Wt_SS1', 'Wt_SS2', 'Wt_SS3', 'Wt_DS1']

        if brand == 'DSN':
            product_ref = dsn_dppl_prod[product]
            image_path = f'IMAGES/{dsn_dppl_dict[product]}/'
        else:
            product_ref = product
            image_path = f'IMAGES/{dppl_dict[product]}/' 

        df = image_df[image_df['Pump Model'] == product_ref]           
        outlet = int(df['Outlet'].tolist()[0])
        df.to_excel('temp/df_ga.xlsx')

        if initialize.duckfoot != 'With Duckfoot':           
            flange_detail = df['Flange Detail'].tolist()[0]   
            cell = self.worksheet['H117']
            cell.value = flange_detail
            cell.alignment = Alignment(wrap_text=True, horizontal='left', vertical='top')

        if int(volt) in [415, 230]:
            ga_image = df['Ga_Image'].tolist()[0]
            cs_image = df['Cs_Image'].tolist()[0]
            ga_image_dfb = df['Ga_Image_Dfb'].tolist()[0]
        else:
            ga_image = df['E_Ga_Image'].tolist()[0]
            cs_image = df['E_Cs_Image'].tolist()[0]
            ga_image_dfb = df['Ga_Image_Dfb'].tolist()[0]

        #bom_ref = cs_image
        ga_image = f'{ga_image}.jpg'
        cs_image = f'{cs_image}.jpg'
        ga_image_dfb = f'{ga_image_dfb}.jpg'

        if vers == 'STD':
            weight_pump = df['Weight Of Pump Set'].tolist()[0]
        else:
            wt_field = f'Wt_{vers}'.title()
            weight_pump = df[wt_field].tolist()[0]

        if initialize.duckfoot == 'With Duckfoot':     
            ga_image = ga_image_dfb
            st_cells = ['C101', 'C150', 'C191', 'H115']
            st_values = [brand_name, brand_name, brand_name, weight_pump ]
            self.logo_dppl(brand_image, 'B101')
            self.insert_image(image_path, ga_image, brand_image, 'B150', 'B157', image_ht=1400, 
                              image_wd=1200, max_height = 800)
            self.insert_image(image_path, cs_image, brand_image, 'B191', 'B199', image_ht=650, 
                              image_wd=330, max_height = 750)
            rows_to_print = [110, 111, 112, 113, 114, 115, 118, 119, 120, 121, 122, 123, 124, 126, 127]
            data = data_gra

            temp_dicty = dict(zip(rows_to_print, data[5:20]))
            #print(temp_dicty)  ### Debug
        else:
            ga_image = ga_image
            st_cells = ['C101', 'C125', 'H115']
            st_values = [brand_name, brand_name, weight_pump ]
            self.insert_image(image_path, ga_image, brand_image, 'B101', 'B117', image_ht=850, 
                              image_wd=350, max_height = 750)
            self.insert_image(image_path, cs_image, brand_image, 'B125', 'B133', image_ht=650, 
                              image_wd=330, max_height = 750)

            rows_to_print = [110, 111, 112, 113, 114]
        df_cells = [f"H{row}" for row in rows_to_print]

        self.write_to_cells(df, st_cells, st_values, df_cells, data[5:])  

        if initialize.duckfoot == 'With Duckfoot':
            df_flange = flange_df[flange_df['NB'] == outlet]
            rows_to_print = [129, 130, 131, 132, 133, 134, 135]
            df_cells = [f"H{row}" for row in rows_to_print]
            data_flange = ['Standard','NB', 'OD of Flange', 'Bolt Circle Dia. (BCD)', 
                           'N No. of Bolts', 'Bolt Hole Dia. ', 'M Bolt Size']
            self.write_to_cells(df_flange, st_cells, st_values, df_cells, data_flange)  
        ################################## CS BOM ######################## 
        df_cs = pd.read_excel('temp/df_cs.xlsx')
        if self.template_file == 'Template_Double_Dia_6_GRA.xlsx':
            row = 199
        else:
            row = 133

        cols = ["F", 'G', 'I']
        st_cells, st_values = [], []

        for i, df1 in df_cs.iterrows():
            df_cells = [f"{col}{row+i}" for col in cols]
            self.write_to_cells(df1, st_cells, st_values, df_cells, df_cs.columns.tolist())

        if initialize.duckfoot == 'With Duckfoot':
            suffix = "_With_Duckfoot"
        else:
            suffix = ""

        excel_volt_files = f'Excel_Files_{volt}_Volt_{vers}{suffix}'
        pdf_volt_files = f'PDF_Files_{volt}_Volt_{vers}{suffix}'

        excel_file = f'{product} {vers}_{volt}_Volts{suffix}.xlsx'
        pdf_file = f'{product} {vers}_{volt}_Volts{suffix}.pdf'            

        if selected_option == "Pump":
            excel_folder, pdf_folder = 'Reports', 'Reports'
        else:
            excel_folder, pdf_folder = self.create_2_levels_subfolders('reports', initialize.series, 
                                                                       excel_volt_files, pdf_volt_files)

        excel_file = excel_file.replace(" ", "_").replace("/", "_")
        report_excel_file = excel_file
        excel_file = os.path.join(excel_folder, excel_file)
        self.workbook.save(excel_file)

        pdf_file = pdf_file.replace(" ", "_").replace("/", "_")
        report_pdf_file = pdf_file
        pdf_file = os.path.join(pdf_folder, pdf_file)

        if selected_option == 'Series':
            excel_pdf.convert(excel_file, pdf_file, self.break_rows, self.end_row)

        #if brand != 'DPPL':
            #self.output_file = 'CURVE_FINAL.pdf'
            #report_file = report_pdf_file
            #shutil.copyfile(pdf_file, self.output_file)
        #else:        
        self.output_file = 'CURVE_FINAL.xlsx' 
        report_file = report_excel_file
        shutil.copyfile(excel_file, self.output_file)       
        #duckfoot = "Without Duckfoot"

        complete_frame = pump_win.create_frame('', 580, 500, 500, 150)
        data_label = ['Processing completed ::: ', f'Report Path : reports/{initialize.series}', f'File Name : {report_file}']
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)

        open_btn = ttk.Button(win, text='Open Document', style='my.TButton', command = self.open_document)
        open_btn.place(x=920, y = 650, width = 150, height = 35)
        buttons.append(open_btn)

        more_btn = ttk.Button(win, text='More Selection? ', style='my.TButton', 
                              command=lambda: pump_win.destroy_all_frames(frames))
        more_btn.place(x=580, y = 650, width = 150, height = 35)
        buttons.append(more_btn)

    def open_document(self):
        os.system(self.output_file)  
        basic_selection()
####################################################################################################### 
class PumpSelector(polyCurve):
    def __init__(self, flow_rates, heads, efficiencies, codes, pump_models, curve_models, low_trim, high_trim):
        self.flow_rates = flow_rates
        self.heads = heads
        self.efficiencies = efficiencies
        self.codes = codes
        self.pump_models = pump_models
        self.curve_models = curve_models
        self.low_trim = low_trim
        self.high_trim = high_trim
        self.flow_unit = flow_unit
        self.desired_flow_rate = desired_flow_rate
        self.desired_head = desired_head
        self.pump_win = pump_win
        self.win = win
        self.main_frame = main_frame
    #==================================================================================================        
    def get_efficiency(self, flow_rate):
        return np.interp(flow_rate, self.flow_rates, self.efficiencies)
    #==================================================================================================    
    def select_pump(self):
        best_pump = []
        best_efficiency = 0.0

        higher_head = (1+higher_margin/100)*self.desired_head
        lower_head = (1-lower_margin/100)*self.desired_head
        lower_head = 0 if lower_head < 0 else lower_head
        higher_flow = (1+higher_margin/100)*self.desired_flow_rate
        lower_flow = (1-lower_margin/100)*self.desired_flow_rate
        lower_flow = 0 if lower_flow < 0 else lower_flow

        for i in range(len(self.flow_rates)):
            if self.heads[i] >= lower_head and self.flow_rates[i] >= lower_flow:
                if self.heads[i] <= higher_head and self.flow_rates[i] <= higher_flow:
                    efficiency = self.get_efficiency(self.flow_rates[i])
                    best_pump.append(i)
        return best_pump    
    #==================================================================================================
    def alt_option(self, min_dia):

        df_master = master_df[master_df['Pump Model'] == self.selected_model]
        df = perform_df[perform_df['Pump Model'] == self.selected_model]

        std_dia = float(df_master['Impeller Dia'].tolist()[0])
        trim_factor = min_dia / std_dia

        df['Q'] = df['Q'].apply(lambda x: x*trim_factor)
        df['H'] = df['H'].apply(lambda x: x*trim_factor**2)
        df['P'] = df['P'].apply(lambda x: x*trim_factor**3)
        df['E'] = round(df['H'] * df['Q'] / (effy_fac * df['P'])*100,1)

        coef_HQ = self.calculate_poly_coef(df.Q, df.H, 3)
        coef_QH = self.calculate_poly_coef(df.H, df.Q, 3)
        coef_PQ = self.calculate_poly_coef(df.Q, df.P, 2)

        Q_duty = self.calculate_curve(self.desired_head, coef_QH)
        P_duty = self.calculate_curve(Q_duty, coef_PQ) 
        H_shut = self.calculate_curve(0, coef_HQ)
        effy_duty = Q_duty * self.desired_head / (effy_fac * P_duty)
        #print(Q_duty, self.desired_head, P_duty, H_shut, effy_duty)

        return Q_duty, P_duty, H_shut, effy_duty
    #==================================================================================================
    def filter_selection(self, df):

        df = df[(df['Trim%'] > self.low_trim) & (df['Trim%'] < self.high_trim)]
        df = df[(df['H_Shut_off'] / self.desired_head -1)*100 > df['Shut_off_factor']]
        df = df[df['Min Head'] < self.desired_head]  
        df = df.sort_values(['Duty kW'])
        df = df[self.cols[:-2]]
        return df
    #==================================================================================================    
    def selection_pump(self):
        pump = Pump(self.flow_rates, self.heads, self.efficiencies)
        self.selected_pump_index = self.select_pump()

        check_codes = [self.codes[idx] for idx in self.selected_pump_index]
        check_models = [self.pump_models[idx] for idx in self.selected_pump_index]
        checked_models = [item for item in check_models if item in self.curve_models]
        self.unavailable_models = [item for item in check_models if item not in checked_models]

        if self.selected_pump_index:
            refined_pump_index = [self.pump_models.index(item) for item in checked_models]
            self.selected_pump_index = refined_pump_index

            self.cols = ["Model", "Head m", f"Flow {self.flow_unit}", "BEP %", 'Std. Dia', 'Trim Dia', 
                         'Trim%', 'Duty kW', 'Duty Effy%', 'Max kW', 'Min Head', 'H_Shut_off', 
                         'Shut_off_factor', 'Flow_factor']
            widths = [150, 75, 110, 80, 80, 80, 60, 90, 100, 90, 90, 90]
            aligns = [W] + [CENTER] * 11

            self.result_df = pd.DataFrame(columns=self.cols)
            self.alternate_df = pd.DataFrame(columns=self.cols)

            filtered_df = master_df.dropna(subset=['Pump Model', 'Head Rise %', 'Flow Tolerance %'])
            self.tolerance_dicty = dict(zip(filtered_df['Pump Model'], 
                                            zip(filtered_df['Head Rise %'], filtered_df['Flow Tolerance %'])
                                        ))

            #print(self.selected_pump_index)   ### Debug
            #print(self.tolerance_dicty)  ### Debug

            for idx in self.selected_pump_index:
                selected_code = self.codes[idx]
                self.selected_model = self.pump_models[idx]
                self.selected_flow = self.flow_rates[idx]
                selected_head = self.heads[idx]
                selected_efficiency = round(self.efficiencies[idx] * 100, 1)
                #print(self.selected_model)   ### Debug           
                #print(self.tolerance_dicty[self.selected_model])    ### Debug

                try:
                    org_dia, trim_dia, min_dia, duty_power, duty_effy, P_max, Q_max, E_max, H_min, H_shut = pump.calculate_dutyParms(selected_code)
                    #print("Result : ",self.selected_model, org_dia, trim_dia, min_dia, duty_power, duty_effy, P_max, Q_max, E_max, H_min, H_shut) ### Debug
                except Exception as e:
                    print(f"Error calculating duty parameters for {selected_code}: {e}")
                    continue

                try:
                    self.output_row_dicty = {"Model": self.selected_model, "Head m": desired_head,
                                        "Flow": round(self.desired_flow_rate, 0), "BEP %": E_max,
                                        "Std. Dia": org_dia, "Trim Dia": math.ceil(trim_dia),
                                        "Trim%": round((1 - trim_dia / org_dia) * 100, 1),
                                        "Duty kW": round(duty_power, 1), "Duty Effy%": round(duty_effy * 100, 1),
                                        "Max kW": round(P_max, 1), "Min Head": round(H_min, 1),
                                        "H_Shut_off": round(H_shut, 1),
                                        "Shut_off_factor" : (1+self.tolerance_dicty[self.selected_model][0]/100),
                                        "Flow_factor" : self.tolerance_dicty[self.selected_model][1]  }

                    #print(self.output_row_dicty) ### Debug

                    if (trim_dia >= min_dia) and (trim_dia <= org_dia):
                        output_row = list(self.output_row_dicty.values())
                        self.result_df.loc[len(self.result_df)] = output_row

                    elif (trim_dia >= 0.9 * min_dia) and (trim_dia <= org_dia):
                        self.selected_flow, duty_power, H_shut, duty_effy = self.alt_option(min_dia)

                        self.output_row_dicty.update({"Flow": round(self.selected_flow,0), 
                                                 "Head m": desired_head,
                                                 "Duty Effy%": round(duty_effy * 100, 1), 
                                                 "Trim Dia": math.ceil(min_dia),
                                                 "Trim%": round((1 - min_dia / org_dia) * 100, 1),
                                                 "Duty kW": round(duty_power, 1), 
                                                 "H_Shut_off": round(H_shut, 1)  })

                    elif (trim_dia <= 1.05*org_dia):
                        self.selected_flow, duty_power, H_shut, duty_effy = self.alt_option(org_dia)

                        self.output_row_dicty.update({"Flow": round(self.selected_flow,0), 
                                                 "Head m": desired_head,
                                                 "Duty Effy%": round(duty_effy * 100, 1), 
                                                 "Trim Dia": math.ceil(org_dia),
                                                 "Trim%": round((1 - min_dia / org_dia) * 100, 1),
                                                 "Duty kW": round(duty_power, 1), 
                                                 "H_Shut_off": round(H_shut, 1)  })  

                    output_row = list(self.output_row_dicty.values())                        
                    self.alternate_df.loc[len(self.alternate_df)] = output_row
                except:
                    pass

            self.alternate_df['Flow_tol'] = abs(1-self.alternate_df[f"Flow {self.flow_unit}"] / self.desired_flow_rate)*100
            self.alternate_df = self.alternate_df[self.alternate_df['Flow_tol'] <= self.alternate_df['Flow_factor']]
            self.result_df = self.filter_selection(self.result_df)
            self.alternate_df = self.filter_selection(self.alternate_df)

            xpos, ypos, wd, ht = 925, 335, 150, 30
            self.data_label = [f' No. of Possible Selections ::: {len(self.result_df)} + {len(self.alternate_df)}']
            self.no_of_records = self.pump_win.create_multiLabel(self.win, self.data_label, xpos, ypos, wd, ht)

            self.frame_result_2 = self.pump_win.create_frame('RECOMMENDATION', 30, 370, 1160, 350)
            self.create_treeview()
        else:
            messagebox.showinfo('Model Not Available', 'Suitable pump model NOT found for the given Duty Parameters')
            try:
                self.frame_result_2.destroy()
            except:
                pass
            self.main_frame.destroy()
    #==================================================================================================
    def create_treeview(self):
        headings = list(self.result_df.columns)
        self.treeview = ttk.Treeview(self.frame_result_2, columns=headings, show='headings')

        tree_style = ttk.Style()
        tree_style.configure("Treeview.Heading", font=("Calibri", 14, 'bold'))
        tree_style.configure("Treeview", font=('Calibri', 14), background="#C8C8FA", rowheight=30)

        self.treeview.column("#0", width=0, stretch=NO)

        for head, align, wd in zip(headings, [W] + [CENTER] * 11, [150, 75, 110, 80, 80, 80, 60, 90, 100, 90, 90, 90]):
            self.treeview.column(head, anchor=align, width=wd, stretch=YES)
            self.treeview.heading(head, text=head, anchor=CENTER)

        # Define row styles
        self.treeview.tag_configure('normal', background='white')
        self.treeview.tag_configure('alternate', background='white')  # Light yellow
        self.treeview.tag_configure('separator_main', background='#a5fabc', font=('Calibri', 13, 'bold'))
        self.treeview.tag_configure('separator_alt', background='#f9fcb1', font=('Calibri', 13, 'bold'))

        # Insert separator for recommended options
        if not self.result_df.empty:
            main_sep_label = ["Duty Point Selection"] + [""] * (len(headings) - 1)
            self.treeview.insert('', 'end', iid='main_separator', values=main_sep_label, tags=('separator_main',))

        # Insert normal selections
        for index, row in self.result_df.iterrows():
            self.treeview.insert('', 'end', values=list(row), tags=('normal',))

        # Insert separator row and alternate selections if any
        if not self.alternate_df.empty:
            alt_sep_label = ["Alternate Options"] + [""] * (len(headings) - 1)
            self.treeview.insert('', 'end', iid='alt_separator', values=alt_sep_label, tags=('separator_alt',))
            for index, row in self.alternate_df.iterrows():
                self.treeview.insert('', 'end', values=list(row), tags=('alternate',))

        self.treeview.pack()
        self.treeview.bind("<ButtonRelease-1>", self.select_record)
    #==================================================================================================    
    def select_record(self, event):
        global product, bom_code, trim_dia, selected_flow, values

        selected_item = self.treeview.focus()
        if selected_item == 'separator_row':
            return  # Ignore clicks on the separator row

        self.values = self.treeview.item(selected_item, 'values')
        values = list(self.values)
        params = list(self.output_row_dicty.keys())
        params = params[:len(values)]
        values_dicty = dict(zip(params, values))

        if self.values:
            product = self.values[0]
            trim_dia = self.values[5]
            selected_flow = self.values[2]
            bom_code = self.codes[self.pump_models.index(product)]

            try:
                self.frame_result_2.destroy()
            except:
                pass
            select_model.master_selection(values_dicty)
#########################################################################################################
################################################ Model Selection ########################################
#########################################################################################################
class ModelSelection(ExcelUtil, PumpSelector):
    def __init__(self, pump_win, master_df, perform_df, data_file, other_sheet, motor_sheet, cable_sheet):

        self.pump_win = pump_win
        self.master_df = master_df
        self.perform_df = perform_df
        self.data_file = data_file
        self.other_sheet = other_sheet
        self.motor_sheet = motor_sheet
        self.cable_sheet = cable_sheet
        self.duckfoot_options = []
        self.duckfoot_combo = None
        self.duckfoot_label = None
        self.perform_cols = ['Pump Model', 'Bom Code', 'Q', 'H', 'P', 'E']
    #================================================================================================== 
    def duty_point(self):
        global selected_option, main_frame, enq_btn, seg_combo

        try:
            main_frame.destroy()
        except:
            pass

        selected_option = 'Pump'
        main_frame = pump_win.create_frame('Duty Condition', 30, 150, 450, 220)
        frames.append(main_frame)

        data_label = ['Product Series : ']

        for i in range(len(data_label)):
            Curr_label = ttk.Label(main_frame, text = data_label[i], font= ('Calibri 14 bold'))
            Curr_label.place(x = 10, y = 30 + i*40)

        seg_combo = ttk.Combobox(main_frame, width=20, value=segments, font=myfont, state='readonly') # Segment Combo box
        seg_combo.current(0)
        seg_combo.place(x = 180, y = 30)
        seg_combo.bind("<<ComboboxSelected>>", self.select_duty) # bind the combobox
    #================================================================================================== 
    def select_duty(self, e):

        global pump_data, series_name
        series_name = seg_combo.get()

        xpos, ypos, wd, ht, x_offset = 10, 70, 150, 30, 200
        data_label = ['Head m', f'Flow rate {flow_unit}']

        df = pd.read_excel('set_default_values.xlsx', sheet_name = 'start_duty')
        default_values = df['start_duty'].tolist()
        default_values[1] *= flow_fac
        #print(default_values)
        pump_data = pump_win.create_display_modify(main_frame, data_label, default_values, xpos, 
                                                   ypos, wd, ht, x_offset)

        enq_btn = ttk.Button(win, text = 'Proceed',style = 'my.TButton', command = self.submit_pump)
        enq_btn.place(x=380, y = 330, width = 90, height = 35)
        buttons.append(enq_btn)
    #==================================================================================================        
    def submit_pump(self):
        global desired_flow_rate, desired_head, pump_models, flow_rates, heads, efficiencies, codes
        global rated_voltage

        desired_head = float(pump_data['Head m'].get())
        desired_flow_rate = float(pump_data[f'Flow rate {flow_unit}'].get())

        pump_df = pd.merge(pump_duty_df, master_df[['Segment', 'Series', 'Pump Model']], 
                           on = 'Pump Model', how='left')
        pump_df = pump_df[pump_df['Segment'] == series_name]

        pump_models = pump_df['Pump Model'].tolist()
        flow_rates = pump_df['Capacity'].tolist()
        heads = pump_df['Head'].tolist()
        codes = pump_df['Pump Model'].tolist()
        efficiencies = pump_df['Pump Efficiency At Duty Point'].tolist()

        section_options = PumpSelector(flow_rates, heads, efficiencies, codes, pump_models, 
                                       curve_models, low_trim, high_trim)
        section_options.selection_pump()
    #================================================================================================== 
    def master_selection(self, update_dicty):
        global df_master, df_header, df_perform, product, master_cols, editable_cols
        global flow_combo, pump_type, pump_series

        self.update_dicty = update_dicty
        editable_cols = ['Bom Code','Pump Model', 'Head', 'Capacity', 'Rated Voltage']

        #df_cs = self.read_cs_bom()
        df_master = master_df[master_df['Pump Model'] == product]
        pump_type = df_master['Segment'].loc[df_master.index[0]]
        initialize.series = df_master['Series'].loc[df_master.index[0]]

        df_header = df_master[editable_cols]
        df_header.reset_index(inplace=True, drop = True)
        self.select_volt()
    #================================================================================================== 
    def moc_details(self):
        global moc_frame, moc_btn, basic_data

        moc_frame = pump_win.create_frame('MOC DETAILS', 580, 150, 600, 315)
        frames.append(moc_frame)

        self.cols_moc = ['Casing_Diffuser_Bowl', 'Impeller', 'Shaft', 'Mechanical Seal Motor', 
                    'Mechanical Seal Pump', 'Fasteners']

        xpos, ypos, wd, ht, x_offset = 10, 10, 300, 30, 220
        if vers == 'STD':
            df_moc = moc_df[moc_df['Series'] == initialize.series]
            basic_data = pump_win.material_update(moc_frame, self.cols_moc, df_moc, xpos, ypos, 
                                                  wd, ht, x_offset)
        else:
            df_moc = moc_df[moc_df['Series'] == initialize.series]
            df_moc = df_moc[df_moc.columns[2:8]]
            mech_seal = df_moc.iloc[0].tolist()[3:5]

            df_moc = series_df.copy()
            vers_moc = [v for v in df_moc[vers].tolist() if not pd.isna(v)]
            del vers_moc[2]
            df_temp = master_df[master_df['Pump Model'] == product]
            motor_id = df_temp['Motor Id'].tolist()[0]
            rating = int(motor_id[:4])
            #print('===',vers_moc)

            if rating >= 40:
                del vers_moc[3]
            else:
                del vers_moc[4]

            vers_moc = vers_moc[:3] + mech_seal + vers_moc[3:]

            pump_win.create_multiLabel(moc_frame, self.cols_moc, 10, 10, 20, 30)
            pump_win.create_multiLabel(moc_frame, vers_moc, 250, 10, 20, 30)

        moc_btn = ttk.Button(win, text = 'Proceed',style = 'my.TButton', command = self.update_param)
        moc_btn.place(x = 1080, y = 425, width = 90, height = 35)
        buttons.append(moc_btn)
    #==================================================================================================
    def read_cs_bom(self):

        if brand == 'DSN':       
            df = image_df[image_df['Pump Model'] == dsn_dppl_prod[product]]
        else:
            df = image_df[image_df['Pump Model'] == product]            
        # print(product)  ### Debug
        # print(df)  ### Debug

        if int(volt) in [415, 230]:
            self.bom_ref = df['Cs_Image'].tolist()[0]
        else:
            self.bom_ref = df['E_Cs_Image'].tolist()[0]

        df_cs = csd_bom_df[csd_bom_df['CS_DRG_NO'] == self.bom_ref]
        df_cs = df_cs.reset_index(drop=True)

        part_no_list = ['Diffuser', 'Bowl', 'Casing', 'Twin Volute (Casing)']
        self.casing_code = df_cs[df_cs['Description'].isin(part_no_list)]['Part No'].tolist()

        part_no_list = ['Lock Nut For Impeller', 'Nylock Nut', 'Nylock Nut For Impeller',
                        'Nut For Impeller', 'Nylock Nut']
        self.fast_code = df_cs[df_cs['Description'].isin(part_no_list)]['Part No'].tolist() + ['99']
        self.fast_code = [str(x) for x in self.fast_code]

        data = ['Part No', 'Description', 'MOC']
        df_cs['Part No'] = df_cs['Part No'].astype(str).str.zfill(2)

        csd_df = df_cs.copy()
        csd_df.to_excel('temp/csd_df.xlsx')

        moc_field = f'MOC_{vers}'
        df_cs = df_cs.rename(columns = {moc_field : 'MOC'})

        df_cs = df_cs[data]
        return df_cs
    #==================================================================================================       
    def update_moc(self, df_update):

        df_cs = self.read_cs_bom()

        if vers == 'STD':
            imp_code = basic_data['Impeller'].get()
            diff_code = basic_data['Casing_Diffuser_Bowl'].get()
            sh_code = basic_data['Shaft'].get()
            seal_pump_code = basic_data['Mechanical Seal Pump'].get()
            seal_motor_code = basic_data['Mechanical Seal Motor'].get()
            fast_code = basic_data['Fasteners'].get()

            # comp_list = [diff_code, imp_code, sh_code, seal_motor_code, seal_pump_code] + [fast_code]*len(self.fast_code) + [imp_code]
            comp_list = [diff_code, imp_code, sh_code, seal_motor_code, seal_pump_code, fast_code, imp_code]            

            for field, val in zip(self.cols_moc, comp_list):
                 df_update[field] = val

            # targets = ["Casing", "Diffuser", "Bowl", "Twin Volute (Casing)", "Impeller", "Shaft", 
            #        "Mechanical Seal For Pump", "Mechanical Seal For Motor", "Fasteners Set"]

            list1 = ["Casing", "Diffuser", "Bowl", "Twin Volute (Casing)"]
            list2 = ["Impeller", "Shaft", "Mechanical Seal For Pump", "Mechanical Seal For Motor"]
            list3 = ['Lock Nut For Impeller', 'Nylock Nut', 'Nylock Nut For Impeller', 'Nut For Impeller', 
                     "Fasteners Set"]
            list4 = ["Neckring", "Neck Ring", "Wear Ring"]

            desc = df_cs['Description'].dropna().astype(str)

            # pick first available from list1
            item1 = next((x for x in list1 if x in desc.values), None)
            items2 = [x for x in list2 if x in desc.values]
            items3 = [x for x in list3 if x in desc.values]
            item4 = next((x for x in list4 if x in desc.values), None)

            part_list = ([item1] if item1 else []) + items2 + items3 + ([item4] if item4 else [])
            comp_list = [diff_code, imp_code, sh_code, seal_motor_code, seal_pump_code] + [fast_code] * len(items3) + [imp_code]            

            for key, value in zip(part_list, comp_list):
                df_cs.loc[df_cs['Description'] == key, 'MOC'] = value

        return df_update, df_cs
    #==================================================================================================     
    def update_param(self):

        df_perform = self.perform_df[self.perform_df['Pump Model'] == product]
        self.df_header = self.master_df[self.master_df['Pump Model'] == product]
        df_perform = df_perform[self.perform_cols]

        self.model_df = self.master_df[self.master_df['Series'] == initialize.series]
        df_temp = self.modify_master(product, vers, volt, initialize.series)

        renamed = {'Model': 'Pump Model', 'Head m': 'Head', 'Flow': 'Capacity', 
                   'BEP %': 'Pump Efficiency At Duty Point', 'Trim Dia': 'Impeller Dia_Max', 
                   'Duty kW': 'Pump Input At Duty Point', 'Duty Effy%': 'Pump Efficiency At Duty Point'}
        self.update_renamed = {renamed.get(k, k): v for k, v in self.update_dicty.items()}

        for col, val in self.update_renamed.items():
            df_temp[col] = val
            #print(col, val)

        df_temp, df_cs = self.update_moc(df_temp)

        df_temp.to_excel('temp/df_temp.xlsx', index=False)
        df_cs.to_excel('temp/df_cs.xlsx', index=False)

        complete_frame = pump_win.create_frame('', 580, 500, 450, 150)
        data_label = ['Please Wait... Processing...']
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)
        pump_win.win.update_idletasks()

        datasheet = ExcelGenerator(df_perform)
        datasheet.create_excel(volt, vers)
    #================================================================================================== 
    #==================================================================================================    
    def select_series(self, e):

        self.segment = self.seg_combo.get()
        df_segment = self.master_df[self.master_df['Segment'] == self.segment]
        series_values = df_segment['Series'].unique().tolist()
        series_values.insert(0, 'Select Product Series')
        self.series_combo.config(value=series_values)
        self.series_combo.current(0)
    #==================================================================================================
    def select_model(self, e):

        global series

        initialize.series = self.series_combo.get()

        if selected_option == 'Series':
            self.prepare_series()
        else:
            df_model = self.master_df[self.master_df['Series'] == initialize.series]
            model_values = df_model['Pump Model'].unique().tolist()
            model_values.insert(0, 'Select Pump Model')

            self.model_combo.config(value=model_values)
            self.model_combo.current(0)
    #==================================================================================================
    def select_volt(self, e=None):

        global product, series

       # print(selected_option)
        if selected_option == 'Model':
            product = self.model_combo.get()
        # elif selected_option == 'Series':
        #     initialize.series = self.series_combo.get()
        #     #self.prepare_series()
        elif selected_option == 'Pump':
            series_name = seg_combo.get()
            self.main_frame = pump_win.create_frame('Voltage & Variant', 30, 380, 450, 160)

            data_label = ['Rated Voltage : ', 'MOC Option : ']

            for i in range(len(data_label)):
                Curr_label = ttk.Label(self.main_frame, text = data_label[i], font= ('Calibri 14'))
                Curr_label.place(x = 10, y = 10 + i*40)

            xpos, ypos = 210, 250
            self.volt_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 160)
            self.volt_combo.bind("<<ComboboxSelected>>", self.select_vari)

            self.vari_combo = pump_win.create_multiCombo([" "], xpos, ypos + 200)
            self.vari_combo.bind("<<ComboboxSelected>>", self.get_vari)

        # Hide duckfoot combo when voltage changes
        self.hide_duckfoot_combo()
        print(initialize.series)
        if selected_option != 'Series':
            if brand == 'DSN':
                self.selected_series = dsn_dppl_dict[product]
            else:
                self.selected_series = dppl_dict[product]
        else:
            self.selected_series = initialize.series

        self.df1 = other_df[other_df['Series'] == self.selected_series]
        voltages = [int(v) for v in self.df1['VOLTAGE'].tolist() if not np.isnan(v)]
       # print(product, series, voltages)

        voltages.insert(0, 'Select Rated Voltage')
        self.volt_combo.config(value=voltages)
        self.volt_combo.current(0)
    #==================================================================================================
    def select_vari(self, e):

        global volt, versions

        volt = self.volt_combo.get()

        # Hide duckfoot combo first when variant changes
        self.hide_duckfoot_combo()

        versions = [v for v in self.df1['VARIANT'].tolist() if not pd.isna(v)]
        full_names = [f"{value} - {key}" for key, value in version_dicty.items() if value in versions]
        versions = full_names
        #df_cs = self.read_cs_bom()

        versions.insert(0, 'Select MOC Option')
        self.vari_combo.config(value=versions)
        self.vari_combo.current(0)
    #==================================================================================================
    def show_duckfoot_combo(self, x_duck = 10, y_label = 215, y_combo = 390):
        """Show and configure duckfoot bend combo box""" 

        try:
            self.duckfoot_options = ['Select Duckfoot Bend', 'With Duckfoot', 'Without Duckfoot']

            self.hide_duckfoot_combo()

            # Create the label first
            self.label_format = {'font' : ('Calibri 14'), 'bg' : "#ECE6F9", 'anchor':"w", 'justify' :"left"}
            self.duckfoot_label = tk.Label(self.main_frame, text="Duckfoot Bend :")
            self.duckfoot_label.place(x=x_duck, y=y_label)
            self.duckfoot_label.config(self.label_format)

            # Create the combo box
            self.duckfoot_combo = self.pump_win.create_multiCombo(self.duckfoot_options, x_duck+200, y_combo)
            self.duckfoot_combo.bind("<<ComboboxSelected>>", self.select_duckfoot)
            self.duckfoot_combo.current(0)

           # print("Duckfoot combo created successfully")

        except Exception as e:
            print(f"Error showing duckfoot combo: {e}")
            self.duckfoot_combo = None
            self.duckfoot_label = None
    #==================================================================================================
    def hide_duckfoot_combo(self):
        """Hide duckfoot bend combo box"""

        try:
            if self.duckfoot_combo is not None:
                if hasattr(self.duckfoot_combo, 'winfo_exists') and self.duckfoot_combo.winfo_exists():
                    self.duckfoot_combo.place_forget()
                self.duckfoot_combo = None

            if self.duckfoot_label is not None:
                if hasattr(self.duckfoot_label, 'winfo_exists') and self.duckfoot_label.winfo_exists():
                    self.duckfoot_label.place_forget()
                self.duckfoot_label = None

        except Exception as e:
            print(f"Error hiding duckfoot combo: {e}")
            self.duckfoot_combo = None
            self.duckfoot_label = None
    #==================================================================================================
    def select_duckfoot(self, e):

        """Handle duckfoot bend selection"""
        try:
            if self.duckfoot_combo is not None:
                initialize.duckfoot = self.duckfoot_combo.get()
                print(f"Selected Duckfoot: {initialize.duckfoot}")

                # Auto-proceed if a valid duckfoot is selected
                if initialize.duckfoot != 'Select Duckfoot Bend':
                    self.proceed_after_duckfoot()

        except Exception as e:
            print(f"Error in select_duckfoot: {e}")

       # print('select_duckfoot : ', initialize.duckfoot)
    #==================================================================================================            
    def proceed_after_duckfoot(self):
        """Proceed with the normal flow after duckfoot selection"""

        # global vers

        # vers = self.vari_combo.get()[:3]

        if selected_option != 'Series':
            enquiry_details()
        else:
            self.prepare_series()
    #==================================================================================================
    def get_vari(self, e):

        global vers
        vers = self.vari_combo.get()[:3]

        initialize.duckfoot = "Without Duckfoot"
       # print(initialize.series)
        if initialize.series in initialize.duckfoot_series:
            if selected_option == 'Pump':
                self.show_duckfoot_combo(x_duck=10, y_label=85, y_combo=490 )
            elif selected_option == 'Model':  
                self.show_duckfoot_combo()
        else:
            self.proceed_after_duckfoot()

        df_cs = self.read_cs_bom()
    #==================================================================================================
    def modify_master(self, product, vers, volt, series):

        #version_df = pd.read_excel(self.data_file, sheet_name="MOC_Voltage", skiprows=0)
        #version_df = pd.read_excel('temp/df_cs.xlsx')

        csd_df = pd.read_excel('temp/csd_df.xlsx')
        version_df = pd.read_excel('temp/csd_df.xlsx')
        version_df = version_df.rename(columns = {'MOC' : 'MOC_STD'})
        moc_field = f'MOC_{vers}'
        #print('****vers', vers, moc_field)   ### Debug
        #print(version_df.columns)  ### Debug
        version_df = version_df[['Description', moc_field]]

        targets = ["Casing", "Diffuser", "Bowl", "Twin Volute (Casing)", "Impeller", "Shaft", 
                   "Mechanical Seal For Pump", "Mechanical Seal For Motor", "Fasteners Set"]

        # ✅ NOW SAFE (Series)
        version_df['Description'] = version_df['Description'].astype(str).str.strip()
        version_df[moc_field] = version_df[moc_field].astype(str).str.strip()

        moc_dicty = (
            version_df[version_df['Description'].isin(targets)]
            .dropna(subset=[moc_field])
            .groupby('Description')[moc_field]
            .agg(lambda x: x.value_counts().idxmax())
            .to_dict()
        )

        #print('MOC Dicty : ', moc_dicty)   ### Debug

        rename_comp = {'Casing': 'Casing_Diffuser_Bowl', 'Diffuser': 'Casing_Diffuser_Bowl', 
                       'Bowl': 'Casing_Diffuser_Bowl', 'Twin Volute (Casing)': 'Casing_Diffuser_Bowl',
                       'Fasteners Set': 'Fasteners'}
        self.moc_dicty = {rename_comp.get(k, k): v for k, v in moc_dicty.items()}

        try:
            lst = [item[:3] for item in versions[1:]]
            lst1 = [item for item in lst if item != "STD"]
            #print('versions, vers, lst, lst1',versions, vers, lst, lst1)  ### Debug
            #print('vers',vers)  ### Debug
            df_temp = self.model_df[self.model_df['Pump Model'] == product]
            motor_id = df_temp['Motor Id'].tolist()[0]
            rating = motor_id[:4]
            volt = int(volt)

            if vers in lst1:
                #print('Self MOC Dicty : ',self.moc_dicty)  ### Debug
                for key, value in self.moc_dicty.items():
                    #print('====',key, value)
                    df_temp[key] = value

            df_temp['Rated Voltage'] = volt
            voltge = f'{int(volt)} Volts'

            if vers != 'STD':
                model_name = f'{product} {vers}'
                df_temp['Pump Model'] = model_name

            if int(volt) not in [415, 230]:
                model_name = f'{product}-{int(volt)}' if vers == 'STD' else f'{product} {vers}-{int(volt)}'
                df_temp['Pump Model'] = model_name

            # Add duckfoot bend information if applicable

            if initialize.series in initialize.duckfoot_series and hasattr(self, 'selected_duckfoot'):
               # print('===>>>', self.selected_duckfoot)
                df_temp['Duckfoot Bend'] = self.selected_duckfoot

            df_motor = motor_df[motor_df['Motor_ID'] == motor_id]
            df_cable = cable_df[cable_df['Series'] == initialize.series]
            df_cable['HP'] = df_cable['HP'].astype(str).str.zfill(4)
            df_cable = df_cable[df_cable['HP'] == rating]

            field_name = f'Curr{str(volt)}'
            df_temp['Rated Current'] = df_motor[field_name].tolist()[0]
            df_temp['Motor Type'] = df_motor['Motor Type'].tolist()[0] + ' Type'
            starting = df_temp['Method Of Starting'].tolist()[0]

            if int(volt) in [415, 230]:
                if starting in ['DOL', 'Soft Starter']:
                    df_temp['Starting Current'] = df_motor['Starting current_D'].iloc[0]
                    df_temp['Size Of Cable'] = df_cable['Size of cable_D_IND'].iloc[0]
                else:
                    df_temp['Starting Current'] = df_motor['Starting current_SD'].iloc[0]
                    df_temp['Size Of Cable'] = df_cable['Size of cable_SD_IND'].iloc[0]
            else:
                df_temp['Method Of Starting'] = 'DOL'
                df_temp['Starting Current'] = df_motor['Starting current_D'].iloc[0]
                df_temp['Size Of Cable'] = df_cable['Size of cable_D_EXP'].iloc[0]

            df_temp['Starting Torque'] = df_motor['Starting Torque'].tolist()[0]
            df_temp.to_excel('temp/df_temp.xlsx', index=False)
            return df_temp

        except Exception as e:
            print(f"Error in modify_master: {e}")
            raise
    #==================================================================================================
    def update_progress(self, counter, total, product, vers, volt):

        global complete_frame
        end_time = time()
        process_time = end_time - start_time
        complete_frame = pump_win.create_frame('Progress so far', 580, 500, 500, 150)

        # Include duckfoot information in progress if applicable
        if initialize.series in initialize.duckfoot_series and hasattr(self, 'selected_duckfoot'):
            data_label = [f'Completed    : {counter} of {total} : {product} - {vers}-{volt} Volts',
                          f'Duckfoot     : {self.selected_duckfoot}',
                          f'Process Time :\t {process_time} secs.']
        else:
            data_label = [f'Completed    : {counter} of {total} : {product} - {vers}-{volt} Volts',
                          f'Process Time :\t {process_time:.2f} secs. ::: {process_time/60:.2f} minutes']

        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)  
        pump_win.win.update_idletasks()
    #==================================================================================================
    def process_update(self, data_label):
        complete_frame = pump_win.create_frame('', 30, 550, 450, 80)
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)
        pump_win.win.update_idletasks()
    #==================================================================================================
    def load_data(self):

        self.series_df = pd.read_excel(self.data_file, sheet_name=self.other_sheet, skiprows=0)
        self.series_df = self.series_df[self.series_df['Series'] == initialize.series]
        self.model_df = self.master_df[self.master_df['Series'] == initialize.series]

        version_df = pd.read_excel(self.data_file, sheet_name="MOC_Voltage", skiprows=0)
        ver_cols = ['Description', 'STD', 'SS1', 'SS2', 'SS3', 'SS4', 'DS1', 'DS2', 'DS3', 'DS4', 'SD1', 'SD2']
        self.version_df = version_df[ver_cols].dropna(subset=ver_cols[1:], how='all')

        moc_dicty = dict(zip(version_df['Description'], version_df[vers]))
        rename_comp = {'Casing': 'Casing_Diffuser_Bowl', 'Fasteners Set': 'Fasteners'}
        self.moc_dicty = {rename_comp.get(k, k): v for k, v in moc_dicty.items()}
    #==================================================================================================
    def prepare_series(self):
        global product, counter, total, start_time, volt, vers, versions

        start_time = time()
        print('Prepare Series : ',initialize.series)
        #self.load_data()
        #volt, vers = '415', 'STD'

        if initialize.series in initialize.duckfoot_series:
            duckfoots = ['With Duckfoot', 'Without Duckfoot']
        else:
            duckfoots = ['Without Duckfoot']

        self.model_df = self.master_df[self.master_df['Series'] == initialize.series]
        self.df1 = other_df[other_df['Series'] == initialize.series]
        voltages = [int(v) for v in self.df1['VOLTAGE'].tolist() if not np.isnan(v)]
        versions = [v for v in self.df1['VARIANT'].tolist() if not pd.isna(v)]
        products = self.model_df['Pump Model'].tolist()
        codes = self.model_df['Bom Code'].tolist()
        print(duckfoots, voltages, versions)
        counter = 1
        total_pdfs = len(duckfoots)*len(voltages) * len(versions) * len(products)
        escaped_products = []

        for volt in voltages:
            for vers in versions:
                for initialize.duckfoot in duckfoots:
                    for code, product in zip(codes, products):
                        #print(counter, product, vers, volt, initialize.duckfoot)
                        try:
                            df_perform = self.perform_df[self.perform_df['Pump Model'] == product]
                            self.df_header = self.master_df[self.master_df['Pump Model'] == product]
                            df_perform = df_perform[self.perform_cols]
                            bom_code = code

                            df_cs = self.read_cs_bom()
                            df_cs.to_excel('temp/df_cs.xlsx', index=False)

                            df_temp = self.modify_master(product, vers, volt, initialize.series)
                            std_dia = df_temp['Impeller Dia'].tolist()[0]
                            df_temp.to_excel('temp/df_temp.xlsx', index=False)

                            self.process_update(['Please Wait... Processing...'])

                            datasheet = ExcelGenerator(df_perform)
                            datasheet.create_excel(volt, vers)

                            self.update_progress(counter, total_pdfs, product, vers, volt)
                        except Exception as e:
                            msg = f'Skipping : {product} | {vers} | {volt} | {initialize.duckfoot}'
                            self.process_update([msg])
                            print('Skipping : ', counter, product, vers, volt, initialize.duckfoot, e)
                            escaped_products.append([product, vers, volt, initialize.duckfoot, e])
                            continue
                        counter = counter + 1
        escaped_products = pd.DataFrame(escaped_products, 
                                        columns=["Model", "Version", "Voltage", "Duckfoot", "Error"])

        with pd.ExcelWriter('Defective Products List.xlsx', engine='xlsxwriter') as writer:
            escaped_products.to_excel(writer, sheet_name='Defective Products', index=False)
            worksheet = writer.sheets['Defective Products']

            # Auto column width
            for i, col in enumerate(escaped_products.columns):
                max_len = max(escaped_products[col].astype(str).map(len).max(),len(col))
                worksheet.set_column(i, i, max_len + 2)

        self.process_update([f'Processing Completed... Total Skipped Models : {len(escaped_products)}'])

        if len(escaped_products) > 0:
            defective_btn = ttk.Button(win, text='Open Defective List', style='my.TButton', command = self.open_defective)
            defective_btn.place(x=280, y = 630, width = 180, height = 35)
            buttons.append(defective_btn)

    def open_defective(self):
            os.startfile('Defective Products List.xlsx')
    #==================================================================================================
    def prepare_model(self):
        """Prepare model for single product selection"""
        try:
            self.load_data()
            code = self.model_df['Bom Code'].tolist()[0]

            df_perform = self.perform_df[self.perform_df['Pump Model'] == product]
            self.df_header = self.master_df[self.master_df['Pump Model'] == product]
            df_perform = df_perform[self.perform_cols]

            df_cs = self.read_cs_bom()
            df_cs.to_excel('temp/df_cs.xlsx', index=False)

            df_temp = self.modify_master(product, vers, volt, initialize.series)
            std_dia = df_temp['Impeller Dia'].tolist()[0]
            df_temp.to_excel('temp/df_temp.xlsx', index=False)

            self.process_update(['Please Wait... Processing...'])
           # print('===>',initialize.duckfoot)
            datasheet = ExcelGenerator(df_perform)
            datasheet.create_excel(volt, vers)

            self.process_update(['Processing Completed...'])

        except Exception as e:
            print(f"Error in prepare_model: {e}")
            raise
    #==================================================================================================
    def selection(self):
        self.main_frame = self.pump_win.create_frame('SELECT PRODUCT', 30, 150, 450, 280)
        data_label = ['Product Segment : ', 'Product Series : ', 'Pump Model : ', 'Rated Voltage :', "Variant :"]

        self.pump_win.create_multiLabel(self.main_frame, data_label, 10, 20, 20, 30)

        xpos, ypos = 210, 150
        segments = self.master_df['Segment'].unique().tolist()
        segments.insert(0, 'Select Product Segment')
        self.seg_combo = self.pump_win.create_multiCombo(segments, xpos, ypos + 40)
        self.seg_combo.bind("<<ComboboxSelected>>", self.select_series)

        self.series_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 80)

        if selected_option == 'Series':
            self.series_combo.bind("<<ComboboxSelected>>", self.select_model)
        else:
            self.series_combo.bind("<<ComboboxSelected>>", self.select_model)
            self.model_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 120)
            self.model_combo.bind("<<ComboboxSelected>>", self.select_volt)

            self.volt_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 160)
            self.volt_combo.bind("<<ComboboxSelected>>", self.select_vari)

            self.vari_combo = pump_win.create_multiCombo([" "], xpos, ypos + 200)
            self.vari_combo.bind("<<ComboboxSelected>>", self.get_vari)
#########################################################################################################
def on_error():
    main_frame.destroy()
    enq_btn.destroy()
    win.option_add('*font', 'Helvetica -16')
    try:
        messagebox.showerror('Curve Data Error', 'Error: Curve data not available.')
        messagebox.config(bg='pink', font=('times', 16, 'italic'))
    except:
        messagebox.showerror('Curve Data Error', 'Error: Curve data not available.', font=("Calibri", 15))
        return
############################################################################################################## 
def pump_select():
    global selected_option
    selected_option = 'Pump'
    select_model.duty_point()

def model_selection():
    global selected_option
    selected_option = 'Model'
    select_model.selection()

def series_selection():
    global selected_option
    selected_option = 'Series'
    select_model.selection()

def Quit():
    try:
        if os.path.exists(TEMP_DIR):
            for item in os.listdir(TEMP_DIR):
                item_path = os.path.join(TEMP_DIR, item)

                if os.path.isfile(item_path) or os.path.islink(item_path):
                    os.unlink(item_path)   # delete file
                elif os.path.isdir(item_path):
                    shutil.rmtree(item_path)  # delete subfolder

            print("Temp folder cleaned")

    except Exception as e:
        print(f"Error cleaning temp folder: {e}")

    win.destroy()
#################################################################################
def basic_selection():
    global main_frame, counter, selected_option, func, duckfoot

    style.configure('my.TButton', font=('Calibri', 14))
    style.map('my.TButton', foreground=[('pressed', 'green'), ('active', 'red')])

    box_width, box_height = 190, 40
    posx, posy, incr = 10, 7, 250

    x, y, w, h = 10, 60, window_width-20, 80
    basic_frame = pump_win.create_frame("Select Option", x, y, w, h, '#C8C8FA')

    if brand == 'ADMIN':
        jobs = {'Duty Point Selection' : "pump_select", 'Model Selection' : "model_selection",
            'Series Selection' : "series_selection", "Quit" : "Quit"}
    else:
        jobs = {'Duty Point Selection' : "pump_select", 'Model Selection' : "model_selection",
             "Quit" : "Quit"}

    for idx, (job, func) in enumerate(jobs.items()):
        command_button = ttk.Button(basic_frame, text = job, style='my.TButton', 
                                    command = eval(func))
        command_button.place(x = posx+idx*incr, y = posy, width = box_width, height = box_height)
###################################################################################
win = tk.Tk()
pump_win = winConfig(win, "Pump Selection", "Version 6.3.2 @Apr 2026" )
pump_win.config_window()
util = otherUtil()
excel_pdf = ExcelToPDF()
frames = []
buttons = []

#########################################################################################################
################################################# Initialization ########################################
#########################################################################################################
# Define file paths
data_path = 'data/'
master_file = data_path + "Master Data pump.xlsx"
cs_bom_file = data_path + "CSD_BOM_Master Data.xlsx"

# Define sheet names
sheet_names = {
    "data_sheet": ("Pump_Data_base", 1),
    "moc_sheet": ("MOC", 0),
    "other_sheet": ("MOC_Voltage", 0),
    "image_sheet": ("IMAGE DATA", 1),
    "curve_sheet": ("Curve Data", 0),
    "cable_sheet" : ("Size of cable", 1),
    "motor_sheet" : ("Motor_Data_Base",1),
    "flange_sheet" : ("Flange Details",1)
}

try:
    with open(master_file, "rb") as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password="dppl2025")  # Replace with actual password if needed
        decrypted_file = BytesIO()
        office_file.decrypt(decrypted_file)
        data_file = decrypted_file
except msoffcrypto.exceptions.DecryptionError:
    data_file = master_file
#======================================================================================================   
def load_sheet(source, sheet_name, skiprows=0):
    try:
        return pd.read_excel(source, sheet_name=sheet_name, skiprows=skiprows, engine="openpyxl")
    except Exception as e:
        print(f"Error loading '{sheet_name}': {e}")
        return pd.DataFrame()

# Load sheets
master_df = load_sheet(data_file, *sheet_names["data_sheet"])
master_df.columns = master_df.columns.str.title()
master_df = master_df[master_df['Impeller Dia'] != 0]
master_df = master_df[~master_df['Impeller Dia'].isnull()]
master_df['Capacity'] = master_df['Capacity'] * flow_fac
dppl_dict = dict(zip(master_df['Pump Model'], master_df['Series']))

if brand == 'DSN':
    dsn_df = pd.read_excel('data/DSN combined.xlsx')
    dsn_df = dsn_df[['DPPL Pump Model', 'DSN Pump Model', 'DSN Series']]
    dsn_df = dsn_df.rename(columns = {'DPPL Pump Model': 'Pump Model'})

    dsn_df = pd.merge(dsn_df, master_df[['Pump Model', 'Series']], on = 'Pump Model', how = 'left')
    dsn_df = dsn_df[dsn_df['Series'].notna()]
    dsn_dppl_dict = dict(zip(dsn_df['DSN Pump Model'], dsn_df['Series']))
    dsn_dppl_prod = dict(zip(dsn_df['DSN Pump Model'], dsn_df['Pump Model']))
    #print(dsn_dppl_dict, dsn_dppl_prod)  ### Debug

if brand == 'ALL PUMPS':
    df = pd.read_excel('set_default_values.xlsx', sheet_name = 'privilages')
    privilages = df[brand].tolist()
    master_df = master_df[master_df['Segment'].isin(privilages)]
#======================================================================================================   
image_df = load_sheet(data_file, *sheet_names["image_sheet"])
image_df.columns = image_df.columns.str.title()

perform_df = load_sheet(data_file, *sheet_names["curve_sheet"])
perform_df['Q'] = perform_df['Q'] * flow_fac
perform_df.columns = perform_df.columns.str.title()
image_df.to_excel('temp/image_df1.xlsx')

if brand == 'DSN':
    master_df = model_convert(master_df, dsn_df)
    master_df = master_df[master_df['Pump Model'].notna()]
    #image_df = model_convert(image_df, dsn_df)
    perform_df = model_convert(perform_df, dsn_df)

moc_df = load_sheet(data_file, *sheet_names["moc_sheet"])
series_df = load_sheet(data_file, *sheet_names["other_sheet"])
other_df = load_sheet(data_file, *sheet_names["other_sheet"])
motor_df = load_sheet(data_file, *sheet_names["motor_sheet"])
cable_df = load_sheet(data_file, *sheet_names["cable_sheet"])
other_df = other_df[['Series', 'VARIANT', 'VOLTAGE']]

if brand == 'DSN':
    moc_df = series_convert(moc_df, dsn_df)
    series_df = series_convert(series_df, dsn_df)
    #other_df = series_convert(other_df, dsn_df)
    cable_df = series_convert(cable_df, dsn_df)

flange_df = load_sheet(data_file, *sheet_names["flange_sheet"])

master_df.to_excel('temp/master_df.xlsx')
perform_df.to_excel('temp/perform_df.xlsx')
image_df.to_excel('temp/image_df.xlsx')
cable_df.to_excel('temp/cable_df.xlsx')
motor_df.to_excel('temp/motor1_df.xlsx')
#======================================================================================================   
perform_df =  perform_df.drop(['Imp Dia'], axis = 1)
curve_models = perform_df['Pump Model'].unique().tolist()
csd_bom_df = pd.read_excel(cs_bom_file)

models = perform_df['Pump Model'].unique().tolist()
#prod_dict = dict(zip(master_df['Segment'], master_df['Pump Model']))
segments = master_df['Segment'].unique().tolist()
segments.insert(0, 'Select Application ')

pump_duty_df = master_df[['Bom Code', 'Pump Model', 'Capacity', 'Head', 'Pump Efficiency At Duty Point', 
                          'Rated Voltage']]
pump_duty_df['Capacity'] = pump_duty_df['Capacity'] * flow_fac 
#====================================================================================================== 
select_model = ModelSelection(pump_win, master_df, perform_df, data_file, sheet_names['other_sheet'][0], 
                              sheet_names['motor_sheet'][0], sheet_names['cable_sheet'][0])

if __name__ == '__main__':
    basic_selection()
win.mainloop()


# In[ ]:


get_ipython().system('jupyter nbconvert --to script pump_selection-May26-ver6.3.7.ipynb')


# In[ ]:




