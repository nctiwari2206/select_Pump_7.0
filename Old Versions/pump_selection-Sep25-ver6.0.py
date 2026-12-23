#!/usr/bin/env python
# coding: utf-8

# In[4]:


import pandas as pd
import numpy as np
import math
from datetime import datetime
import os
#from win32com.client import Dispatch
#import win32com.client
import threading
import time
import psutil
from pathlib import Path
import msoffcrypto
from io import BytesIO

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
#########################################################################################################
#data_path = 'data/'
reports_path = 'reports/'
output_file_name = reports_path + 'CURVE_FINAL.xlsx'
output_pdf_name = reports_path + 'CURVE_FINAL.pdf'
################################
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
#################################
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
##############################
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

def model_convert(convert_df, dsn_df):
    model_mapping = dsn_df.set_index('Pump Model')['DSN Pump Model'].to_dict()
    series_mapping = dsn_df.set_index('Series')['DSN Series'].to_dict()

    result_df = convert_df.copy()
    result_df['Pump Model'] = result_df['Pump Model'].map(model_mapping)
    result_df['Series'] = result_df['Series'].map(series_mapping)
    result_df = result_df[result_df['Series'].notna()]
    return result_df

def series_convert(convert_df, dsn_df):
    series_mapping = dsn_df.set_index('Series')['DSN Series'].to_dict()
    
    result_df = convert_df.copy()
    result_df['Series'] = result_df['Series'].map(series_mapping)
    result_df = result_df[result_df['Series'].notna()]
    return result_df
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
    "motor_sheet" : ("Motor_Data_Base",1)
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
    #print(dsn_dppl_dict, dsn_dppl_prod)

if brand == 'ALL PUMPS':
    df = pd.read_excel('set_default_values.xlsx', sheet_name = 'privilages')
    privilages = df[brand].tolist()
    master_df = master_df[master_df['Segment'].isin(privilages)]
##################################################################### 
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
    # caution_note = 'This Document is a property of DSN Services & Solutions Pvt. Ltd. '
    # caution_note = caution_note + '& is loaned under the express '
    # caution_note = caution_note + 'condition that it shall not be used to the detriment of the '
    # caution_note = caution_note + 'interests of DSN Services & Solutions Pvt. Ltd.'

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
    
master_df.to_excel('temp/master_df.xlsx')
perform_df.to_excel('temp/perform_df.xlsx')
image_df.to_excel('temp/image_df.xlsx')
cable_df.to_excel('temp/cable_df.xlsx')
motor_df.to_excel('temp/motor1_df.xlsx')
##################################################################### 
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

    def display_message(self):
        global wait_frame, wait_btn
        
        final_output = [f"Please Wait!!! Initializing master data...."] 
        wait_frame = self.create_frame('Please Wait', 400, 400, 400, 100)
        xpos, ypos, wd, ht = 30, 10, 250, 30
        self.create_multiLabel(wait_frame, final_output, xpos, ypos, wd, ht)
    
    def create_frame_win(self, text, xpos, ypos, wd, ht , frame_format):
        output_frame = tk.Label(win, text = text)
        output_frame.place(x = xpos, y = ypos, width = wd, height = ht)
        output_frame.config(frame_format)
        return output_frame

    def create_frame(self, text, xpos, ypos, wd, ht , color = "#ECE6F9"):
        output_frame = tk.LabelFrame(win, text = text, bg = color, font= ('Calibri 14 bold'), bd= 5)
        output_frame.place(x = xpos, y = ypos, width = wd, height = ht)
        if text != 'Select Option':
            frames.append(output_frame)
        return output_frame

    def create_multiLabel(self, frame_name, label_list, xpos, ypos, wd, ht, incr = 0):

        if incr == 0:
            incr = self.line_dist
            
        for idx, label in enumerate(label_list):
            Curr_label = tk.Label(frame_name, text = label)
            Curr_label.place(x = xpos, y = ypos + idx*incr)
            Curr_label.config(self.label_format)
            
    def create_multiCombo(self, label_list, xpos, ypos):
        # Segment Combo box
        seg_combo = ttk.Combobox(win, width=22, value=label_list, font=myfont, state='readonly')
        seg_combo.current(0)
        seg_combo.place(x = xpos, y = ypos)
        # bind the combobox
        #seg_combo.bind("<<ComboboxSelected>>", selection)
        return seg_combo

    def StringVar_dicty(self, label_list):
        
        string_vars = [tk.StringVar() for _ in range(len(label_list))]
        basic_data = dict(zip(label_list, string_vars))
        return basic_data      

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
               
    def material_update(self, frame_name, label_list, df, xpos, ypos, wd, ht, x_offset):

        basic_data = self.StringVar_dicty(label_list)
        self.create_multiLabel(frame_name, label_list, xpos, ypos, wd, ht)
        
        for idx, (key, value) in enumerate(basic_data.items()):
            
            component = util.remove_nan(df[key].unique().tolist())
            #print(component)
            comp = df_master[key].loc[df_master.index[0]].strip()
            #print(comp)
            Curr_combobox = 'Comb' + key
            Curr_combobox = ttk.Combobox(frame_name, width = 14, textvariable = value, font = myfont, state='readonly')
            Curr_combobox['values'] = component
            Curr_combobox.current(component.index(comp))
            Curr_combobox.place(x = xpos + x_offset, y = ypos + idx*self.line_dist, width = wd, height = ht)
        return basic_data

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
        
    def destroy_all_frames(self, frames):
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
    
    def solve(self, x, const_pump, const_sys):
        y1 = const_pump[0]*x**4 + const_pump[1]*x**3 + const_pump[2]*x**2 + const_pump[3]*x + const_pump[4] 
        y2 = const_sys[0]*x**4 + const_sys[1]*x**3 + const_sys[2]*x**2 + const_sys[3]*x + const_sys[4] 
        return y1 - y2

    def calculate_curve(self, x, const_pump):
        y1 = const_pump[0]*x**4 + const_pump[1]*x**3 + const_pump[2]*x**2 + const_pump[3]*x + const_pump[4]  
        return y1

    def calculate_poly_coef(self, x, y, deg_poly):
        poly_model = np.poly1d(np.polyfit(x, y, deg_poly))
        coef_poly = [poly_model[4], poly_model[3], poly_model[2], poly_model[1], poly_model[0]]
        return coef_poly
        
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
    
    def remove_nan(self, oldlist):
        newlist = [x for x in oldlist if pd.isnull(x) == False]
        return newlist

    def convert_title_case_list(self, lst1):
        title_case_list = []
        for item in lst1:
            title_case_list.append(item.title())
        return title_case_list    

    def zero_fill(self, var, num):
        var = (num-len(var))*'0'+ var
        return var

    def count_decimal_digits(self, number):
        number_str = str(number)

        if '.' in number_str:
            # Find the index of the decimal point
            decimal_index = number_str.index('.')
            decimal_digits = len(number_str) - decimal_index - 1
            return decimal_digits
        else:
            return 0
        
    def populate_cell(self, r, c, val, align):
        cell = worksheet.cell(row = r, column = c)
        cell.value = val
    
        if c in align:
            cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        else:           
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            
    def populate_merged_cell(self, r, beg, end, val):
        start_cell = beg + str(r)
        end_cell = end + str(r)
        cell_range = start_cell + ':' + end_cell
        worksheet.merge_cells(cell_range)
        worksheet[start_cell] = val
        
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

    def get_efficiency(self, flow_rate):

        return np.interp(flow_rate, self.flow_rates, self.efficiencies)

    def select_pump(self, desired_flow_rate, desired_head):
        best_pump = []
        best_efficiency = 0.0

        higher_head = (1+higher_margin/100)*desired_head
        lower_head = (1-lower_margin/100)*desired_head
        lower_head = 0 if lower_head < 0 else lower_head
        higher_flow = (1+higher_margin/100)*desired_flow_rate
        lower_flow = (1-lower_margin/100)*desired_flow_rate
        lower_flow = 0 if lower_flow < 0 else lower_flow
        #print('===',higher_head, lower_head, '===',higher_flow, lower_flow)
        #print(self.flow_rates, self.heads)
        for i in range(len(self.flow_rates)):
            if self.heads[i] >= lower_head and self.flow_rates[i] >= lower_flow:
                #print('First Loop',self.heads[i], lower_head, 'Q = ',self.flow_rates[i], lower_flow, pump_models[i])
                if self.heads[i] <= higher_head and self.flow_rates[i] <= higher_flow:
                    #print('Second Loop', self.heads[i], higher_head, 'Q = ',self.flow_rates[i], higher_flow)
                    efficiency = self.get_efficiency(self.flow_rates[i])
                    best_pump.append(i)
        return best_pump
    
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

        #print(df_master)
        std_dia = float(df_master['Impeller Dia'].loc[df_master.index[0]])  
        min_dia = float(df_master['Impeller Dia_Min'].loc[df_master.index[0]])  
        imp_dia = max((duty_H/operating_head)**0.5, (duty_Q/operating_flow))*std_dia
        #print('=====',std_dia)
        return imp_dia, std_dia, min_dia
        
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
    
    def calculate_dutyParms(self, selected_model):
        global df_trim

        #print(selected_model)
        duty_Q = desired_flow_rate
        duty_H = desired_head

        df_master = master_df[master_df['Pump Model'] == selected_model]
        df_perform = perform_df[perform_df['Pump Model'] == selected_model]
        #print(df_master, df_perform)
        ################################### Curve fitting and coefficient Calculation ##################   
        coef_pump = self.calculate_poly_coef(df_perform.Q, df_perform.H, 4)
        coef_power = self.calculate_poly_coef(df_perform.Q, df_perform.P, 4)
        max_flow = int(round(df_perform['Q'].max(),0))

        imp_dia, std_dia, min_dia,  = self.calculate_trim(duty_Q, duty_H, df_master, coef_pump, max_flow)
        trim_factor = imp_dia / std_dia
        df_trim, H_duty, P_duty, H_shut, effy_duty = self.trim_curve(duty_Q, duty_H, df_perform, trim_factor)
        #print(df_trim, H_duty, P_duty, H_shut, effy_duty)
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
def calculate_perform():
    global P_duty, Effy_duty

    std_dia, imp_dia, min_dia, P_duty, effy_duty, P_max, Q_max, effy_max, H_min, H_shut = pump.calculate_dutyParms(bom_code)
    
    if base_minH > duty_minH or base_minH > H_min:    
        Q_max = pump.calculate_curve(duty_minH, coef_QH_trim)
        P_max = pump.calculate_curve(Q_max, coef_PQ_trim)
        effy_max = Q_max *duty_minH / (effy_fac * P_max)*100
        
        dicty = {'Q' : Q_max, 'H' : duty_minH, 'P' : P_max, 'E' : effy_max}
        for key, value in dicty.items():    
            df_trim.iloc[-1, df_trim.columns.get_loc(key)] = value

    update_dicty = {'Impeller Dia' : round(imp_dia,1), 'Pump Input At Duty Point' : round(P_duty,2), 
                   'Pump Efficiency At Duty Point' : round(effy_duty,4), 
                    'Input Power At Duty Point' : round(P_duty / df_master['Motor Efficiency At Duty Point'],2)}
    
    for key, value in update_dicty.items():
         df_master[key] = value

    df_temp.to_excel('temp/df_temp.xlsx', index = False)
    datasheet = ExcelGenerator(df_perform)
    datasheet.create_excel()
##############################################################################################
def select_model(e):
    global series_name, series_code, model_combo
    series_name = seg_combo.get()
    
    model_df = master_df[master_df['Segment'] == series_name]
    model_values = model_df['Pump Model'].unique().tolist()
    model_values.insert(0, 'Select Pump Model')
    
    model_combo.config(value=model_values)
    model_combo.current(0)
    #model_combo.place(x = 200, y = 240)
    model_combo.bind("<<ComboboxSelected>>", select_master)
##############################################################################################
def display_records():  
    global df, disp_data, input1_frame, submit_btn, headerList, desired_flow_rate, desired_head, product
    
    df = df_header.copy()
    #df['Capacity'] = int(float(selected_flow))
    headerList = ['Pump Model', 'Head', 'Capacity', 'Rated Voltage', 'MOC Option' ]
    #print(df)
    product = df['Pump Model'].tolist()[0]
    df['Rated Voltage'] = volt
    df['MOC Option'] = vers
    df = df.fillna('')
    df = df[headerList]
    
    if pump_series in no_trim:
        desired_head = df_master['Head'].loc[df_master.index[0]]
        desired_flow_rate = round(df_master['Capacity'].loc[df_master.index[0]]*flow_fac,0)
    
    #print(df.columns)
    if selected_option == 'Pump':
        df['Capacity'] = int(float(selected_flow))
        df['Head'] = desired_head
    elif selected_option == 'Offer':
        df['Capacity'] = df['Capacity']*flow_fac
        
    default_values = df.loc[0, :].values.tolist()
    unitList = [' ', 'm', f'{flow_unit}', 'Volts', '']

    xpos, ypos, wd, ht_frame = 30, 380, 450, (len(headerList)+2)*40
    input1_frame = pump_win.create_frame('INPUT DETAILS', xpos, ypos, wd, ht_frame)
    frames.append(input1_frame)   
    
    disable_entries = headerList[1:]
    xpos, ypos, wd, ht, x_offset = 10, 10, 200, 30, 160
    disp_data = pump_win.create_display_modify(input1_frame, headerList, default_values, xpos, ypos, wd, ht, 
                                               x_offset, disable_entries)

    xpos, ypos, wd, ht = 380, 10, 20, 30
    pump_win.create_multiLabel(input1_frame, unitList, xpos, ypos, wd, ht)
    
    xpos, ypos, wd, ht, x_offset = 10, 10, 200, 30, 180
    submit_btn = ttk.Button(win, text = 'Proceed', style = 'my.TButton', command = save_records)
    submit_btn.place(x = 380, y = 380 + ht_frame-40, width = 90, height = 35)
    buttons.append(submit_btn)
        
def save_records():
    global series, excel_folder, pdf_folder, df_temp, df_perform
    
    for i, item in enumerate(headerList):
        try:
            df.loc[0, item] = float(disp_data[item].get())
        except:
            df.loc[0, item] = disp_data[item].get()
            
    df.to_excel(reports_path+'mod_header.xlsx', index = False)

    if selected_option == 'Offer':
        prepare_model()
    else: 
        df_perform, df_temp = update_dutyParms(product, trim_dia)
        series = df_temp['Series'].tolist()[0]
        df_temp = modify_master(df_temp, product, vers, volt, series)
        excel_volt_files = f'Excel_Files_{volt}_Volt'
        pdf_volt_files = f'PDF_Files_{volt}_Volt'

        excel_folder, pdf_folder = create_2_levels_subfolders('reports', series, excel_volt_files, pdf_volt_files)
        moc_details()

def update_dutyParms(selected_model, trim_dia):

    duty_Q = desired_flow_rate
    duty_H = desired_head

    df_master = master_df[master_df['Pump Model'] == selected_model]
    df_perform = perform_df[perform_df['Pump Model'] == selected_model]

    std_dia = float(df_master['Impeller Dia'].tolist()[0])
    trim_dia = float(trim_dia)

    trim_factor = trim_dia / std_dia

    df_trim = df_perform.copy()
    df_trim['Q'] = df_perform['Q'].apply(lambda x: x*trim_factor)
    df_trim['H'] = df_perform['H'].apply(lambda x: x*trim_factor**2)
    df_trim['P'] = df_perform['P'].apply(lambda x: x*trim_factor**3)
    df_trim['E'] = df_perform['E']
    # df_trim.to_excel('temp/df_trim.xlsx')
    # df_master.to_excel('temp/df_master.xlsx')
    
    curve = polyCurve()
    coef_HQ_trim = curve.calculate_poly_coef(df_trim.Q, df_trim.H, 3)
    coef_QH_trim = curve.calculate_poly_coef(df_trim.H, df_trim.Q, 3)
    coef_PQ_trim = curve.calculate_poly_coef(df_trim.Q, df_trim.P, 2)

    H_duty = curve.calculate_curve(duty_Q, coef_HQ_trim)
    P_duty = curve.calculate_curve(duty_Q, coef_PQ_trim) 
    H_shut = curve.calculate_curve(0, coef_HQ_trim)
    effy_duty = duty_Q * duty_H / (effy_fac * P_duty)
       
    P_max = round(df_trim['P'].max(),1)
    H_min = round(df_trim['H'].min(),1)
    Q_max = round(df_trim['Q'].max(),0)
    E_max = round(df_trim['E'].max(),1)     
    motor_effy = float(df_master['Motor Efficiency At Duty Point'].tolist()[0])
    pump_effy = effy_duty / motor_effy
    
    update_dicty = {'Pump Input At Duty Point' : round(P_duty,2), 
                    'Pump Efficiency At Duty Point' : round(effy_duty,4), 
                    'Input Power At Duty Point' : round(P_duty/motor_effy,2), 
                    'Impeller Dia_Max' : trim_dia,  
                    'Head' : duty_H, 
                    'Capacity' : duty_Q
                   }

    for key, value in update_dicty.items():
         df_master[key] = value

    return df_trim, df_master
    
def modify_master(model_df, product, vers, volt, series):

    df1 = pd.read_excel(data_file, sheet_name=sheet_names['other_sheet'][0], skiprows=0)
    df1 = df1[df1['Series'] == series]
    versions = [v for v in df1['VARIANT'].tolist() if not pd.isna(v)]

    # motor_df = pd.read_excel(data_file, sheet_name=sheet_names['motor_sheet'][0], skiprows=1)
    # cable_df = pd.read_excel(data_file, sheet_name=sheet_names['cable_sheet'][0], skiprows=1)

    version_df = pd.read_excel(data_file, sheet_name="MOC_Voltage", skiprows=0)
    ver_cols = ['Description', 'STD', 'SS1', 'SS2', 'SS3', 'SS4', 'DS1', 'DS2', 'DS3', 'DS4', 'SD1', 'SD2']
    version_df = version_df[ver_cols].dropna(subset=ver_cols[1:], how='all')

    moc_dicty = dict(zip(version_df['Description'], version_df[vers]))
    rename_comp = {'Casing': 'Casing_Diffuser_Bowl', 'Fasteners Set': 'Fasteners'}
    moc_dicty = {rename_comp.get(k, k): v for k, v in moc_dicty.items()}
      
    lst1 = [item for item in versions if item != "STD"]
    df_temp = model_df[model_df['Pump Model'] == product]
    # std_dia = df_temp['Impeller Dia'].tolist()[0]
    
    # h_lower, h_higher = map(float, df_temp['Operating Range'].tolist()[0].split("-"))  
    # trim_factor = float(trim_dia) / float(std_dia)
    # h_lower *= trim_factor ** 2
    # h_higher *= trim_factor ** 2
    # df_temp['Operating Range'] = f"{int(h_lower)}-{int(h_higher)}"
    df_temp['Operating Range'] = f"-"
    
    motor_id = df_temp['Motor Id'].tolist()[0]
    rating = motor_id[:4]
    volt = int(volt)
    
    if vers in lst1:
        for key, value in moc_dicty.items():
            df_temp[key] = value

        if int(rating) / 10 >= 40:
            df_temp['Shaft'] = 'Stubbed AISI 304 & AISI 431'

    df_temp['Rated Voltage'] = volt
    voltge = f'{int(volt)} Volts'

    if vers != 'STD':
        model_name = f'{product} {vers}'
        df_temp['Pump Model'] = model_name

    if int(volt) not in [415, 230]:
        model_name = f'{product}-{int(volt)}' if vers == 'STD' else f'{product} {vers}-{int(volt)}'
        df_temp['Pump Model'] = model_name

    df_motor = motor_df[motor_df['Motor_ID'] == motor_id]
    df_cable = cable_df[cable_df['Series'] == series]
    #print(series, df_cable)
    df_cable['HP'] = df_cable['HP'].astype(str).str.zfill(4)
    #cable_df.to_excel('temp/cable_df.xlsx')
    df_cable = df_cable[df_cable['HP'] == rating]

    #print(rating, df_cable)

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
    return df_temp
###############################################################################################    
def moc_details():
    global cols_moc, moc_frame, moc_btn, basic_data
    
    moc_frame = pump_win.create_frame('MOC DETAILS', 580, 150, 600, 315)
    frames.append(moc_frame)
    
    cols_moc = ['Casing_Diffuser_Bowl', 'Impeller', 'Shaft', 'Mechanical Seal Motor', 
                'Mechanical Seal Pump', 'Fasteners']
    
    xpos, ypos, wd, ht, x_offset = 10, 10, 300, 30, 220
    if vers == 'STD':
        df_moc = moc_df[moc_df['Series'] == pump_series]
        basic_data = pump_win.material_update(moc_frame, cols_moc, df_moc, xpos, ypos, wd, ht, x_offset)
    else:
        df_moc = moc_df[moc_df['Series'] == pump_series]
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
        
        pump_win.create_multiLabel(moc_frame, cols_moc, 10, 10, 20, 30)
        pump_win.create_multiLabel(moc_frame, vers_moc, 250, 10, 20, 30)
    
    moc_btn = ttk.Button(win, text = 'Proceed',style = 'my.TButton', command = update_moc)
    moc_btn.place(x = 1080, y = 425, width = 90, height = 35)
    buttons.append(moc_btn)

def update_moc():
    
    if vers == 'STD':
        imp_code = basic_data['Impeller'].get()
        diff_code = basic_data['Casing_Diffuser_Bowl'].get()
        sh_code = basic_data['Shaft'].get()
        seal_pump_code = basic_data['Mechanical Seal Pump'].get()
        seal_motor_code = basic_data['Mechanical Seal Motor'].get()
        fast_code = basic_data['Fasteners'].get()
    

        comp_list = [diff_code, imp_code, sh_code, seal_motor_code, seal_pump_code, fast_code]

        for idx, (field, val) in enumerate(zip(cols_moc, comp_list)):
             df_temp[field] = val

    complete_frame = pump_win.create_frame('', 580, 500, 450, 150)
    data_label = ['Please Wait... Processing...']
    pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)
    pump_win.win.update_idletasks()

    df_temp.to_excel('temp/df_temp.xlsx', index = False)
    datasheet = ExcelGenerator(df_perform)
    datasheet.create_excel()
###################################################################################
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

    if selected_option == 'Offer':
        select_model.prepare_model()
    else:
        display_records()
#########################################################################################
def update_master():
    global worksheet, duty_Q, duty_H, freq_mod, df_master, current_factor, duty_minH, base_minH
    cols_to_drop = editable_cols[2:]
    cols_to_drop.append('Bom Code')
    df_master = master_df[master_df['Pump Model'] == product]
    df_base = df_master.copy()
    
    df_master = df_master.drop(cols_to_drop, axis = 1)
    df_header = pd.read_excel(reports_path+'mod_header.xlsx')
    df_master = pd.merge(df_master, df_header, on = 'Pump Model', how = 'left')
    
    df_perform = perform_df[perform_df['Pump Model'] == product]
    df_perform['Q'] = df_perform['Q']
    df_perform.to_excel(reports_path+'perform.xlsx', index = False)
    
    df_master.to_excel(reports_path+'mod_master.xlsx', index = False)
    
    duty_H = df_master['Head'].loc[df_master.index[0]]
    duty_Q = df_master['Capacity'].loc[df_master.index[0]]
    
    base_H = df_base['Head'].loc[df_base.index[0]]
    
    duty_minH = df_master['Min. Head'].loc[df_master.index[0]]
    base_minH = df_base['Min. Head'].loc[df_base.index[0]]

    base_Q = df_base['Capacity'].loc[df_base.index[0]]
    base_Q = base_Q 

    freq_mod = df_master['Frequency'].loc[df_master.index[0]]
    freq_base = df_base['Frequency'].loc[df_base.index[0]] 
    
    voltage_mod = df_master['Rated Voltage'].loc[df_master.index[0]]
    voltage_base = df_base['Rated Voltage'].loc[df_base.index[0]] 
    
    current_factor = voltage_base / voltage_mod if voltage_mod != voltage_base else 1
       
    df_master['Rated Current'] = df_master['Rated Current'].astype(float)
    df_master['Rated Current'] = df_master['Rated Current'] * current_factor
    df_master['Rated Current'] = df_master['Rated Current'].round(1)
    
    if duty_H != base_H or duty_Q != base_Q or duty_minH != base_minH:
        calculate_perform()   
    elif freq_mod != freq_base:
        calculate_perform()
    else:
        df_temp.to_excel('temp/df_temp.xlsx', index = False)
        datasheet = ExcelGenerator(df_perform)
        datasheet.create_excel()
#######################################################################################################
def logo_dppl():
    dppl_image = openpyxl.drawing.image.Image(data_path +'DPPL_Logo.png')
    h, w = dppl_image.height, dppl_image.width
    aspect_ratio = w / h
    scale_factor = 65 / h
    resized_height = h * scale_factor
    dppl_image.width, dppl_image.height = resized_height * aspect_ratio, resized_height
    return dppl_image
###############################################################################################
########################################### Create Excel output  ##############################
###############################################################################################
def close_all_excel_instances():
    """Closes all running instances of Microsoft Excel."""
    for process in psutil.process_iter(attrs=['pid', 'name']):
        if process.info['name'] and 'EXCEL.EXE' in process.info['name']:
            try:
                os.kill(process.info['pid'], 9)  # Forcefully terminate the process
                print(f"Closed Excel process with PID: {process.info['pid']}")
            except Exception as e:
                print(f"Error closing Excel process {process.info['pid']}: {e}")
##########################################################################################################
class ExcelGenerator:

    def __init__(self, df_perform):
        self.df_perform = df_perform
        self.df_perform = df_perform.reset_index(drop=True)
        self.image_wd = 340
        self.image_ht = 700
        self.logo_ht = 62

        self.df_temp = pd.read_excel('temp/df_temp.xlsx')
        if selected_option == "Pump":
            self.df_temp['Capacity'] = int(float(selected_flow))

        self.cols = [
            'Pump Model', 'Motor Rating', 'Capacity', 'Head', 'Pump Efficiency At Duty Point', 
            'Outlet', 'Frequency', 'Rated Voltage', 'Max Solid Size Handling', 'Speed', 
            'Pump Input At Duty Point', 'No Of Stage', 'Impeller Dia', 'Impeller Dia_Max', 
            'Impeller Dia_Min', 'Impeller Type', 'Ref. No.', 'Rev.'
        ]

        missing_cols = [col for col in self.cols if col not in self.df_temp.columns]
        
        if missing_cols:
            raise ValueError(f"Missing required columns in df_temp: {missing_cols}")
    
        self.df_header = self.df_temp[self.cols]
        self.max_dia = self.df_temp.at[0, 'Impeller Dia_Max']
        self.min_dia = self.df_temp.at[0, 'Impeller Dia_Min']
    
        # Choose correct template based on impeller diameter
        template_file = 'Template_Double_Dia_6.xlsx'
        if self.max_dia == self.min_dia:
            template_file = 'Template_Single_Dia_6.xlsx'
        
        format_file = os.path.join(data_path + template_file)
    
        # Load Excel template
        close_all_excel_instances()
        self.workbook = openpyxl.load_workbook(format_file)
        self.worksheet = self.workbook['Output']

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

    ########################################################   
    def populate_merged_cell(self, r, beg, end, val, alignment=None):
        start_cell = f'{beg}{r}'
        end_cell = f'{end}{r}'
        self.worksheet.merge_cells(f'{start_cell}:{end_cell}')
        
        cell = self.worksheet[start_cell]
        cell.value = val
    
        if alignment is None:
            alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
        cell.alignment = alignment

    def logo_dppl(self, brand_image, loc_logo):
        logo_image = openpyxl.drawing.image.Image(data_path +brand_image)
        h, w = logo_image.height, logo_image.width
        aspect_ratio = w / h
        scale_factor = self.logo_ht / h
        resized_height = h * scale_factor
        logo_image.width, logo_image.height = resized_height * aspect_ratio, resized_height
        self.worksheet.add_image(logo_image, loc_logo)

    def insert_image(self, image_path, ga_image, brand_image, loc_logo, loc_image, image_ht, image_wd):
        self.logo_dppl(brand_image, loc_logo)
       # print(image_path, ga_image)
        image = openpyxl.drawing.image.Image(os.path.join(image_path, ga_image))
        h, w = image.height, image.width
        aspect_ratio = w / h
        scale_factor_ht = image_ht / h
        scale_factor_wd = image_wd / w
        scale_factor = min(scale_factor_wd, scale_factor_ht)
        resized_height = h * scale_factor
        if resized_height > 750:
            resized_height = 750
        #print(h,w,aspect_ratio,scale_factor_ht,scale_factor_wd,resized_height)
        image.width, image.height = resized_height * aspect_ratio, resized_height  
        self.worksheet.add_image(image, loc_image) 
    #####################################################################################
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
    
        # Re-merge previously unmerged ranges
        for range_str, merged_range in original_merged_ranges.items():
            try:
                self.worksheet.merge_cells(range_str)
            except Exception as e:
                print(f"Error re-merging {range_str}: {e}")
    
        return success_count
    ##########################################################################  
    def create_excel(self):
        
        self.logo_dppl(brand_image, 'B1')
        ref_no = self.df_temp.at[0, 'Ref. No.']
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
        st_cells = ['C1', 'H1', 'L4', 'C9', 'L1', 'N3', 'R3', 'W3', 'B53', 'B99']#, 'H122', 'B173']
        st_values = [brand_name, doc_no, f'Flow {flow_unit}', flow_unit, effy_fac, 
        self.max_dia, self.min_dia, max_dia, note_3, note_2]#, note_3, note_2]
        
        # if brand == 'DSN':
        #     note_2 = f'2. {caution_note}'
        #     note_3 = f'3. {caution_note}'
        #     st_cells = ['C1', 'H1', 'L4', 'C9', 'L1', 'N3', 'R3', 'W3', 'B53', 'B99', 'H122', 'B176']
        #     st_values = [brand_name, doc_no, f'Flow {flow_unit}', flow_unit, effy_fac, 
        #           self.max_dia, self.min_dia, max_dia, note_3, note_2, note_3, note_2]
        # else:
        #     st_cells = ['C1', 'H1', 'L4', 'C9', 'L1', 'N3', 'R3', 'W3']
        #     st_values = [brand_name, doc_no, f'Flow {flow_unit}', flow_unit, effy_fac, 
        #           self.max_dia, self.min_dia, max_dia]

        # Mapping for DataFrame-driven values
        df_cells = ['C7', 'D8', 'D9', 'D10', 'D12', 'I7', 'I8', 'I9', 'I10', 'I12']
        df_values = ['Pump Model', 'Motor Rating', 'Capacity', 'Head', 'Outlet', 
                      'Frequency', 'Rated Voltage', 'Max Solid Size Handling', 
                      'Speed', 'No Of Stage']

        self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, df_values)
        
        # Populate customer and project name if available
        self.worksheet['C4'] = locals().get('cust_name', " ")
        self.worksheet['C5'] = locals().get('proj_name', " ")
 
        # Populate scaled performance data
        per_cols = ['Q', 'H', 'P']
        df1 = perform_df.loc[perform_df['Pump Model'] == product, per_cols].reset_index(drop=True)

        row = 5
        cols = ['U', 'V', 'W']
        st_cells, st_values = [], []
        
        for i, df_per in df1.iterrows():
            df_cells = [f"{col}{row+i}" for col in cols]
            self.write_to_cells(df_per, st_cells, st_values, df_cells, per_cols)
        ##################################### Technical Data Sheet ##############################  
        '''
        data = ['Pump Model', 'No Of Stage', 'Head', 'Capacity', 'Operating Range', 'Pump Input At Duty Point', 
                'Pump Efficiency At Duty Point', 'Speed', 'Direction Of Rotation', 'Max Solid Size Handling', 
                'Impeller Type', 'Outlet', 'Motor Type','Motor Rating', 'Rated Voltage', 'Rated Current', 
                'Frequency', 'Input Power At Duty Point', 'Motor Efficiency At Duty Point', 'Starting Current', 
                'Starting Torque', 'Class Of Insulation', 'Type Of Protection', 'Method Of Starting', 
                'Size Of Cable', 'Overall Efficiency Of Pump Set', 'Casing_Diffuser_Bowl', 'Impeller', 'Shaft', 
                'Mechanical Seal Pump', 'Mechanical Seal Motor', 'Fasteners']
        '''
        data2 = ['Direction Of Rotation', 'Impeller Type', 'Motor Type', 'Rated Current', 
                'Motor Efficiency At Duty Point', 'Starting Current', 'Starting Torque', 'Class Of Insulation', 
                'Type Of Protection', 'Method Of Starting', 'Size Of Cable', 'Casing_Diffuser_Bowl', 'Impeller', 
                'Shaft', 'Mechanical Seal Pump', 'Mechanical Seal Motor', 'Fasteners']
        
        self.logo_dppl(brand_image, 'B55')

        if brand == 'DSN':
            self.worksheet['G62'] = brand
        
        #voltage_freq = self.df_temp['Rated Voltage'].tolist()[0][:3] +' / '+self.df_temp['Frequency'].tolist()[0][:2]
        
        rows_to_print = [71,73,75,79, 82,83,84,85,86,87,88,91,92,93,94,95]
        df_cells = [f"G{row}" for row in rows_to_print]

        st_cells = ['C55']
        st_values = [brand_name]
        
        self.write_to_cells(self.df_temp, st_cells, st_values, df_cells, data2)  
        casing_type = self.df_temp['Casing / Bowl /Diffuser'].tolist()[0] 
        self.worksheet['C91'] = casing_type
#####################################################
        moc_cols = ['Impeller', 'Mechanical Seal Motor', 'Mechanical Seal Pump', 'Shaft', 'Fasteners', 
                        'Casing_Diffuser_Bowl']
        if vers == 'STD':
            imp_code = df['Impeller'].tolist()[0]
            seal_motor_code = df['Mechanical Seal Motor'].tolist()[0]
            seal_pump_code = df['Mechanical Seal Pump'].tolist()[0]  
            sh_code = df['Shaft'].tolist()[0]
            fast_code = df['Fasteners'].tolist()[0]    
            diff_code = df['Casing_Diffuser_Bowl'].tolist()[0]     
            
            #df['Overall Efficiency Of Pump Set'] = df['Pump Efficiency At Duty Point'] * df['Motor Efficiency At Duty Point']
            
            values = [imp_code, seal_motor_code, seal_pump_code, sh_code, fast_code, diff_code]
            moc_dicty = dict(zip(moc_cols, values))
            
            for key, value in moc_dicty.items():
                df[key] = value
        ################################## GA Drawing ########################  
        qnty = 1
        data = ['Ga_Image', 'Cs_Image', 'Pump Model', '(Hp/Kw)', 'Outlet', 'Minimum Submergence Req.', 
                'Height Of Pump Set', 'Max. Outer Diameter / Length', 'Max. Outer Diameter / Width', 
                'Pump Center To Pump Outlet', 'Weight Of Pump Set']

        #image_path = f'IMAGES/{series}/'
        if brand == 'DSN':
            product_ref = dsn_dppl_prod[product]
            image_path = f'IMAGES/{dsn_dppl_dict[product]}/'
        else:
            product_ref = product
            image_path = f'IMAGES/{dppl_dict[product]}/' 
            
        df = image_df[image_df['Pump Model'] == product_ref]
            
        print(image_path, product_ref, product)
        #print(image_df)
        
        if int(volt) in [415, 230]:
            ga_image = df['Ga_Image'].tolist()[0]
            cs_image = df['Cs_Image'].tolist()[0]
        else:
            ga_image = df['E_Ga_Image'].tolist()[0]
            cs_image = df['E_Cs_Image'].tolist()[0]
    
        bom_ref = cs_image
        ga_image = f'{ga_image}.jpg'
        cs_image = f'{cs_image}.jpg'
    
        self.insert_image(image_path, ga_image, brand_image, 'B101', 'B117', image_ht=850, image_wd=350)
        self.insert_image(image_path, cs_image, brand_image, 'B125', 'B133', image_ht=650, image_wd=330)

        if vers == 'STD':
            weight_pump = df['Weight Of Pump Set'].tolist()[0]
        else:
            wt_field = f'wt_{vers}'.title()
            weight_pump = df[wt_field].tolist()[0]

        rows_to_print = [110,111,112,113,114,115]
        df_cells = [f"H{row}" for row in rows_to_print]

        st_cells = ['C101', 'C125']
        st_values = [brand_name, brand_name ]
        
        self.write_to_cells(df, st_cells, st_values, df_cells, data[5:])        
        ################################## CS BOM ######################## 
        df1 = csd_bom_df[csd_bom_df['CS_DRG_NO'] == bom_ref]
        df1 = df1.reset_index(drop=True)
  
        data = ['Part No', 'Description', 'MOC']
        df1['Part No'] = df1['Part No'].astype(str).str.zfill(2)

        moc_field = f'MOC_{vers}'
        df1 = df1.rename(columns = {moc_field : 'MOC'})
        
        casing_dicty = {'Diffuser': '06', 'Bowl': '05', 'Casing': '05', 'Twin Volute (Casing)': '05A'}
        casing_code = casing_dicty[casing_type]
        casing_code = '05' if series == 'HD_Series' else casing_code

        if vers == 'STD':
            moc_dicty = {'08' : imp_code, '15' : seal_motor_code, '14' : seal_pump_code, 
                         '12' : sh_code, '99' : fast_code, casing_code : diff_code,  
                         '18' : fast_code, '18A' : fast_code}
            
            for key, value in moc_dicty.items():
                df1.loc[df1['Part No'] == key, 'MOC'] = value

        df1 = df1[data]
        row = 133
        cols = ["F", 'G', 'I']
        st_cells, st_values = [], []
        
        for i, df_cs in df1.iterrows():
            df_cells = [f"{col}{row+i}" for col in cols]
            self.write_to_cells(df_cs, st_cells, st_values, df_cells, data)
            
        excel_file = f'{product} {vers}_{volt}_Volts.xlsx'
        excel_file = excel_file.replace(" ", "_").replace("/", "_")
        report_excel_file = excel_file
        excel_file = os.path.join(excel_folder, excel_file)
        self.workbook.save(excel_file)

        pdf_file = f'{product} {vers}_{volt}_Volts.pdf'
        pdf_file = pdf_file.replace(" ", "_").replace("/", "_")
        report_pdf_file = pdf_file
        pdf_file = os.path.join(pdf_folder, pdf_file)
        #excel_to_pdf(excel_file, pdf_file)
        
        #if brand != 'DPPL':
            #self.output_file = 'CURVE_FINAL.pdf'
            #report_file = report_pdf_file
            #shutil.copyfile(pdf_file, self.output_file)
        #else:        
        self.output_file = 'CURVE_FINAL.xlsx' 
        report_file = report_excel_file
        shutil.copyfile(excel_file, self.output_file)       

        complete_frame = pump_win.create_frame('', 580, 500, 450, 150)
        data_label = ['Processing completed ::: ', f'Report Path : reports/{series}', f'File Name : {report_file}']
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)

        open_btn = ttk.Button(win, text='Open Document', style='my.TButton', command = self.open_document)
        open_btn.place(x=850, y = 670, width = 150, height = 35)
        buttons.append(open_btn)
        
        more_btn = ttk.Button(win, text='More Selection? ', style='my.TButton', 
                              command=lambda: pump_win.destroy_all_frames(frames))
        more_btn.place(x=580, y = 670, width = 150, height = 35)
        buttons.append(more_btn)
            
    def open_document(self):
        os.system(self.output_file)  
        basic_selection()
#############################################################################################
def select_master(e):
    
    global product
    product = model_combo.get()
    master_selection()

def master_selection():
    global df_master, df_header, df_perform, product, master_cols, editable_cols
    global flow_combo, pump_type, pump_series
    
    editable_cols = ['Bom Code','Pump Model', 'Head', 'Capacity', 'Rated Voltage']
    
    df_master = master_df[master_df['Pump Model'] == product]
    pump_type = df_master['Segment'].loc[df_master.index[0]]
    pump_series = df_master['Series'].loc[df_master.index[0]]
    
    df_header = df_master[editable_cols]
    df_header.reset_index(inplace=True, drop = True)
    select_voltage()
    
def select_voltage():
    global volt_combo, version
    series_name = seg_combo.get()

    volt_frame = pump_win.create_frame('Voltage & Variant', 30, 380, 450, 130)
    frames.append(volt_frame)
    
    data_label = ['Rated Voltage : ', 'MOC Option : ']

    for i in range(len(data_label)):
        Curr_label = ttk.Label(volt_frame, text = data_label[i], font= ('Calibri 14'))
        Curr_label.place(x = 10, y = 10 + i*40)

    if brand == 'DSN':
        dppl_series = dsn_dppl_dict[product]
    else:
        dppl_series = dppl_dict[product]
    df1 = other_df[other_df['Series'] == dppl_series]
    #df1 = series_df[series_df['Series'] == pump_series]
    lst = df1['VOLTAGE'].unique().tolist()
    voltage = [int(item) for item in lst if not np.isnan(item)]

    lst = df1['VARIANT'].unique().tolist()
    version = [item for item in lst if not pd.isna(item)]
    full_names = [f"{value} - {key}" for key, value in version_dicty.items() if value in version]
    version = full_names

    volt_combo = ttk.Combobox(win, width=20, value=[" "],  font=myfont, state='readonly') # Model Combo box
    #model_combo.current(0)
    volt_combo.place(x = 200, y = 410)

    voltage.insert(0, 'Select Rated Voltage')
    volt_combo.config(value=voltage)
    volt_combo.current(0)
    #model_combo.place(x = 200, y = 240)
    volt_combo.bind("<<ComboboxSelected>>", select_variant)

def select_variant(e):
    global vari_combo, volt
    volt = volt_combo.get()

    vari_combo = ttk.Combobox(win, width=20, value=[" "],  font=myfont, state='readonly') # Model Combo box
    #model_combo.current(0)
    vari_combo.place(x = 200, y = 450)

    version.insert(0, 'Select MOC Option')
    vari_combo.config(value=version)
    vari_combo.current(0)
    #model_combo.place(x = 200, y = 480)
    vari_combo.bind("<<ComboboxSelected>>", duty_vari)

def duty_vari(e):
    global vers
    vers = vari_combo.get()[:3]
    enquiry_details()
################################################################################## 
def pump_select():
    global selected_option, main_frame, enq_btn, seg_combo
    selected_option = 'Pump'

    try:
        main_frame.destroy()
    except:
        pass

    main_frame = pump_win.create_frame('Duty Condition', 30, 150, 450, 220)
    frames.append(main_frame)

    data_label = ['Product Series : ']

    for i in range(len(data_label)):
        Curr_label = ttk.Label(main_frame, text = data_label[i], font= ('Calibri 14 bold'))
        Curr_label.place(x = 10, y = 30 + i*40)
    
    seg_combo = ttk.Combobox(win, width=20, value=segments, font=myfont, state='readonly') # Segment Combo box
    seg_combo.current(0)
    seg_combo.place(x = 200, y = 200)
    seg_combo.bind("<<ComboboxSelected>>", select_duty) # bind the combobox

def select_duty(e):

    global pump_data, series_name
    series_name = seg_combo.get()
    
    xpos, ypos, wd, ht, x_offset = 10, 70, 150, 30, 200
    data_label = ['Head m', f'Flow rate {flow_unit}']
    
    df = pd.read_excel('set_default_values.xlsx', sheet_name = 'start_duty')
    default_values = df['start_duty'].tolist()
    default_values[1] *= flow_fac
    #print(default_values)
    pump_data = pump_win.create_display_modify(main_frame, data_label, default_values, xpos, ypos, wd, ht, x_offset)

    enq_btn = ttk.Button(win, text = 'Proceed',style = 'my.TButton', command = submit_pump)
    enq_btn.place(x=380, y = 330, width = 90, height = 35)
    buttons.append(enq_btn)
    
def submit_pump():
    global desired_flow_rate, desired_head, pump_models, flow_rates, heads, efficiencies, codes, rated_voltage
    
    desired_head = float(pump_data['Head m'].get())
    desired_flow_rate = float(pump_data[f'Flow rate {flow_unit}'].get())

    pump_df = pd.merge(pump_duty_df, master_df[['Segment', 'Series', 'Pump Model']], on = 'Pump Model', how='left')
    pump_df = pump_df[pump_df['Segment'] == series_name]

    pump_models = pump_df['Pump Model'].tolist()
    flow_rates = pump_df['Capacity'].tolist()
    heads = pump_df['Head'].tolist()
    codes = pump_df['Pump Model'].tolist()
    efficiencies = pump_df['Pump Efficiency At Duty Point'].tolist()

    section_options = PumpSelector(flow_rates, heads, efficiencies, codes, pump_models, curve_models, low_trim, 
                                   high_trim)
    section_options.selection_pump()
#########################################################################################################
################################################ Model Selection ########################################
#########################################################################################################
def delete_folder_and_contents(folder_path):
    """Delete the entire folder and its contents."""
    if os.path.exists(folder_path):
        try:
            shutil.rmtree(folder_path)  # Delete the folder and all of its contents
            print(f"Folder {folder_path} and all its contents have been deleted.")
        except Exception as e:
            print(f"Error deleting {folder_path}: {e}")
    else:
        print(f"Folder {folder_path} does not exist.")

def close_open_excel_files():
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
###################################
def excel_to_pdf(excel_path, pdf_path):
    try:
        close_open_excel_files()
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False  # Run Excel in the background
        wb = excel.Workbooks.Open(excel_path)
        wb.ExportAsFixedFormat(0, pdf_path)
        wb.Close(False)
        excel.Quit()

    except Exception as e:
        print(f"Error: {e}")

def create_2_levels_pdffolders(parent, level10, level21):
    # Define subfolders for excel and pdf files
    reports_folder = os.path.join(os.getcwd(), parent)  # Get current working directory and append "reports"
    level10_folder = os.path.join(reports_folder, f'{level10}')
    level21_folder = os.path.join(level10_folder, level21)
    #level22_folder = os.path.join(level10_folder, level22)
    
    #delete_folder_and_contents(level10_folder)
    #delete_folder_and_contents(level21_folder)
    #delete_folder_and_contents(level22_folder)
    
    # Create subfolders if they don't exist
    os.makedirs(level10_folder, exist_ok=True)
    os.makedirs(level21_folder, exist_ok=True)
    #os.makedirs(level22_folder, exist_ok=True)

    return level21_folder

def create_2_levels_subfolders(parent, level10, level21, level22):
    # Define subfolders for excel and pdf files
    reports_folder = os.path.join(os.getcwd(), parent)  # Get current working directory and append "reports"
    level10_folder = os.path.join(reports_folder, f'{level10}')
    level21_folder = os.path.join(level10_folder, level21)
    level22_folder = os.path.join(level10_folder, level22)
    
    #delete_folder_and_contents(level10_folder)
    #delete_folder_and_contents(level21_folder)
    #delete_folder_and_contents(level22_folder)
    
    # Create subfolders if they don't exist
    os.makedirs(level10_folder, exist_ok=True)
    os.makedirs(level21_folder, exist_ok=True)
    os.makedirs(level22_folder, exist_ok=True)

    return level21_folder, level22_folder
##################################################################################################
class ModelSelection:
    def __init__(self, pump_win, master_df, perform_df, data_file, other_sheet, motor_sheet, cable_sheet):
        self.pump_win = pump_win
        self.master_df = master_df
        self.perform_df = perform_df
        self.data_file = data_file
        self.other_sheet = other_sheet
        self.motor_sheet = motor_sheet
        self.cable_sheet = cable_sheet
        
    def select_series(self, e):
        self.segment = self.seg_combo.get()
        df_segment = self.master_df[self.master_df['Segment'] == self.segment]
        series_values = df_segment['Series'].unique().tolist()
        series_values.insert(0, 'Select Product Series')

        self.series_combo.config(value=series_values)
        self.series_combo.current(0)

    def select_model(self, e):
        global series

        series = self.series_combo.get()
        df_model = self.master_df[self.master_df['Series'] == series]
        model_values = df_model['Pump Model'].unique().tolist()
        model_values.insert(0, 'Select Pump Model')

        self.model_combo.config(value=model_values)
        self.model_combo.current(0)

    def select_volt(self, e):
        global product, series
        if selected_option != 'Series':
            product = self.model_combo.get()
        else:
            series = self.series_combo.get()
            
        #df1 = pd.read_excel(self.data_file, sheet_name=self.other_sheet, skiprows=0)
        if brand == 'DSN':
            dppl_series = dsn_dppl_dict[product]
        else:
            dppl_series = dppl_dict[product]
        df1 = other_df[other_df['Series'] == dppl_series]
        #print('df1',df1)
        voltages = [int(v) for v in df1['VOLTAGE'].tolist() if not np.isnan(v)]
        print(series, voltages)

        voltages.insert(0, 'Select Rated Voltage')
        self.volt_combo.config(value=voltages)
        self.volt_combo.current(0)

    def select_vari(self, e):
        global volt, versions
        volt = self.volt_combo.get()
        #df1 = pd.read_excel(self.data_file, sheet_name=self.other_sheet, skiprows=0)
        if brand == 'DSN':
            dppl_series = dsn_dppl_dict[product]
        else:
            dppl_series = dppl_dict[product]
        df1 = other_df[other_df['Series'] == dppl_series]
        versions = [v for v in df1['VARIANT'].tolist() if not pd.isna(v)]
        full_names = [f"{value} - {key}" for key, value in version_dicty.items() if value in versions]
        versions = full_names
        
        versions.insert(0, 'Select MOC Option')
        #print(df1,versions)
        self.vari_combo.config(value=versions)
        self.vari_combo.current(0)

    def get_vari(self, e):
        global vers
        vers = self.vari_combo.get()[:3]
        
        if selected_option != 'Series':
            enquiry_details()
        else:
            self.prepare_series()

    def modify_master(self, product, vers, volt, series):
        #lst = versions[1:]
        lst = [item[:3] for item in versions[1:]]
        lst1 = [item for item in lst if item != "STD"]
        df_temp = self.model_df[self.model_df['Pump Model'] == product]
        motor_id = df_temp['Motor Id'].tolist()[0]
        rating = motor_id[:4]
        volt = int(volt)
       # print(vers, lst, lst1) 
        
        if vers in lst1:
            for key, value in self.moc_dicty.items():
                df_temp[key] = value

            if int(rating) / 10 >= 40:
                df_temp['Shaft'] = 'Stubbed AISI 304 & AISI 431'

        df_temp['Rated Voltage'] = volt
        voltge = f'{int(volt)} Volts'

        if vers != 'STD':
            model_name = f'{product} {vers}'
            df_temp['Pump Model'] = model_name

        if int(volt) not in [415, 230]:
            model_name = f'{product}-{int(volt)}' if vers == 'STD' else f'{product} {vers}-{int(volt)}'
            df_temp['Pump Model'] = model_name

        df_motor = motor_df[motor_df['Motor_ID'] == motor_id]
        df_cable = cable_df[cable_df['Series'] == series]
        df_cable['HP'] = df_cable['HP'].astype(str).str.zfill(4)
        df_cable = df_cable[df_cable['HP'] == rating]

        field_name = f'Curr{str(volt)}'
        df_temp['Rated Current'] = df_motor[field_name].tolist()[0]
        df_temp['Motor Type'] = df_motor['Motor Type'].tolist()[0] + ' Type'
        starting = df_temp['Method Of Starting'].tolist()[0]
        
        # print(rating)
        # print("="*40)  
        # df_temp.to_excel('temp/df_temp.xlsx')
        # print(df_temp)
        # print("="*40)
        # print(df_motor)
        # print("="*40)
        # print(series, rating)
        # print(df_cable)
        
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
        
        return df_temp

    def update_progress(self, counter, total, product, vers, volt):

        global complete_frame
        end_time = time()
        process_time = round((end_time - start_time),2)
        complete_frame = pump_win.create_frame('Progress so far', 580, 500, 500, 150)
        data_label = [ 
            f'Completed    : {counter} of {total} : {product} - {vers}-{volt} Volts',
            f'Process Time :\t {process_time} secs.'
        ]
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)  
        pump_win.win.update_idletasks()  # Force UI update

    def process_update(self, data_label):
        complete_frame = pump_win.create_frame('', 150, 550, 300, 80)
        #data_label = ['Please wait!!! Processing...']
        pump_win.create_multiLabel(complete_frame, data_label, 10, 20, 20, 30)
        pump_win.win.update_idletasks()

    def load_data(self):

        global excel_folder, pdf_folder
        
        self.series_df = pd.read_excel(self.data_file, sheet_name=self.other_sheet, skiprows=0)
        self.series_df = self.series_df[self.series_df['Series'] == series]
        self.model_df = self.master_df[self.master_df['Series'] == series]

        version_df = pd.read_excel(self.data_file, sheet_name="MOC_Voltage", skiprows=0)
        ver_cols = ['Description', 'STD', 'SS1', 'SS2', 'SS3', 'SS4', 'DS1', 'DS2', 'DS3', 'DS4', 'SD1', 'SD2']
        self.version_df = version_df[ver_cols].dropna(subset=ver_cols[1:], how='all')

        moc_dicty = dict(zip(version_df['Description'], version_df[vers]))
        rename_comp = {'Casing': 'Casing_Diffuser_Bowl', 'Fasteners Set': 'Fasteners'}
        self.moc_dicty = {rename_comp.get(k, k): v for k, v in moc_dicty.items()}

        self.perform_cols = ['Pump Model', 'Bom Code', 'Q', 'H', 'P', 'E']

        excel_volt_files = f'Excel_Files_{volt}_Volt'
        pdf_volt_files = f'PDF_Files_{volt}_Volt'
        
        #if brand == 'DPPL':
        excel_folder, pdf_folder = create_2_levels_subfolders('reports', series, excel_volt_files, pdf_volt_files)
        #else:
            #pdf_folder = create_2_levels_pdffolders('reports', series, pdf_volt_files)
            
    def prepare_series(self):
        global product, counter, total, start_time
        
        start_time = time()
        self.load_data()
        products = self.model_df['Pump Model'].tolist()
        codes = self.model_df['Bom Code'].tolist()
        #util = otherUtil()
        ########################################
        counter = 1
        for code, product in zip(codes, products):
            df_perform = self.perform_df[self.perform_df['Pump Model'] == product]
            self.df_header = self.master_df[self.master_df['Pump Model'] == product]
            df_perform = df_perform[self.perform_cols]
            bom_code = code

            df_temp = self.modify_master(product, vers, volt, series)
            std_dia = df_temp['Impeller Dia'].tolist()[0]

            self.process_update(['Please Wait... Processing...'])
            df_temp.to_excel('temp/df_temp.xlsx', index = False)
            datasheet = ExcelGenerator(df_perform)
            datasheet.create_excel()

            self.update_progress(counter, len(products), product, vers, volt)
            counter = counter + 1
            
        self.process_update(['Processing Completed...'])

    def prepare_model(self):
        
        self.load_data()
        code = self.model_df['Bom Code'].tolist()[0]
        #util = otherUtil()

        df_perform = self.perform_df[self.perform_df['Pump Model'] == product]
        self.df_header = self.master_df[self.master_df['Pump Model'] == product]
        df_perform = df_perform[self.perform_cols]

        df_temp = self.modify_master(product, vers, volt, series)
        #print('df_temp',df_temp)
        std_dia = df_temp['Impeller Dia'].tolist()[0]
        
        self.process_update(['Please Wait... Processing...'])
        df_temp.to_excel('temp/df_temp.xlsx', index = False)
        datasheet = ExcelGenerator(df_perform)
        datasheet.create_excel()

    def selection(self):
        self.main_frame = self.pump_win.create_frame('SELECT PRODUCT', 30, 150, 450, 250)
        data_label = ['Product Series : ', 'Product Series : ', 'Pump Model : ', 'Rated Voltage :', "Variant :"]

        self.pump_win.create_multiLabel(self.main_frame, data_label, 10, 20, 20, 30)

        xpos, ypos = 210, 150
        segments = self.master_df['Segment'].unique().tolist()
        segments.insert(0, 'Select Product Segment')
        self.seg_combo = self.pump_win.create_multiCombo(segments, xpos, ypos + 40)
        self.seg_combo.bind("<<ComboboxSelected>>", self.select_series)

        self.series_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 80)
        if selected_option != 'Series':
            self.series_combo.bind("<<ComboboxSelected>>", self.select_model)
            self.model_combo = self.pump_win.create_multiCombo([" "], xpos, ypos + 120)
            self.model_combo.bind("<<ComboboxSelected>>", self.select_volt)
        else:
            self.series_combo.bind("<<ComboboxSelected>>", self.select_volt)
     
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
        
    def get_efficiency(self, flow_rate):
        return np.interp(flow_rate, self.flow_rates, self.efficiencies)
    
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

    def filter_selection(self, df):

        df = df[(df['Trim%'] > self.low_trim) & (df['Trim%'] < self.high_trim)]
        df = df[(df['H_Shut_off'] / self.desired_head -1)*100 > df['Shut_off_factor']]
        df = df[df['Min Head'] < self.desired_head]  
        df = df.sort_values(['Duty kW'])
        df = df[self.cols[:-2]]
        return df
    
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
    
            self.cols = ["Model", "Head m", f"Flow {self.flow_unit}", "BEP %", 'Std. Dia', 'Trim Dia', 'Trim%', 
                    'Duty kW', 'Duty Effy%', 'Max kW', 'Min Head', 'H_Shut_off', 'Shut_off_factor', 'Flow_factor']
            widths = [150, 75, 110, 80, 80, 80, 60, 90, 100, 90, 90, 90]
            aligns = [W] + [CENTER] * 11
    
            self.result_df = pd.DataFrame(columns=self.cols)
            self.alternate_df = pd.DataFrame(columns=self.cols)
            
            filtered_df = master_df.dropna(subset=['Pump Model', 'Head Rise %', 'Flow Tolerance %'])
            self.tolerance_dicty = dict(zip(filtered_df['Pump Model'], 
                                            zip(filtered_df['Head Rise %'], filtered_df['Flow Tolerance %'])
                                        ))
            for idx in self.selected_pump_index:
                selected_code = self.codes[idx]
                self.selected_model = self.pump_models[idx]
                self.selected_flow = self.flow_rates[idx]
                selected_head = self.heads[idx]
                selected_efficiency = round(self.efficiencies[idx] * 100, 1)
    
                try:
                    org_dia, trim_dia, min_dia, duty_power, duty_effy, P_max, Q_max, E_max, H_min, H_shut = pump.calculate_dutyParms(selected_code)
                except Exception as e:
                    print(f"Error calculating duty parameters for {selected_code}: {e}")
                    continue

                output_row_dicty = {"Model": self.selected_model, "Head m": desired_head,
                                    "Flow": round(self.desired_flow_rate, 0), "BEP %": E_max,
                                    "Std. Dia": org_dia, "Trim Dia": math.ceil(trim_dia),
                                    "Trim%": round((1 - trim_dia / org_dia) * 100, 1),
                                    "Duty kW": round(duty_power, 1), "Duty Effy%": round(duty_effy * 100, 1),
                                    "Max kW": round(P_max, 1), "Min Head": round(H_min, 1),
                                    "H_Shut_off": round(H_shut, 1),
                                    "Shut_off_factor" : (1+self.tolerance_dicty[self.selected_model][0]/100),
                                    "Flow_factor" : self.tolerance_dicty[self.selected_model][1]  }
    
                if (trim_dia >= min_dia) and (trim_dia <= org_dia):
                    output_row = list(output_row_dicty.values())
                    self.result_df.loc[len(self.result_df)] = output_row
                    
                elif (trim_dia >= 0.9 * min_dia) and (trim_dia <= org_dia):
                    self.selected_flow, duty_power, H_shut, duty_effy = self.alt_option(min_dia)
                    
                    output_row_dicty.update({"Flow": round(self.selected_flow,0), "Head m": desired_head,
                                            "Duty Effy%": round(duty_effy * 100, 1), "Trim Dia": math.ceil(min_dia),
                                            "Trim%": round((1 - min_dia / org_dia) * 100, 1),
                                            "Duty kW": round(duty_power, 1), "H_Shut_off": round(H_shut, 1)  })
                    
                    output_row = list(output_row_dicty.values())                        
                    self.alternate_df.loc[len(self.alternate_df)] = output_row

            self.alternate_df['Flow_tol'] = abs(1-self.alternate_df[f"Flow {self.flow_unit}"] / self.desired_flow_rate)*100
            self.alternate_df = self.alternate_df[self.alternate_df['Flow_tol'] <= self.alternate_df['Flow_factor']]
            self.result_df = self.filter_selection(self.result_df)
            self.alternate_df = self.filter_selection(self.alternate_df)

            # if (len(self.result_df) == 0) & (len(self.alternate_df) ==0):
            #     messagebox.showinfo('Model Not Available', 'Suitable pump model NOT found for the given Duty Parameters')
            # else:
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
    ################################################################################################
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
    
    def select_record(self, event):
        global product, bom_code, trim_dia, selected_flow
        selected_item = self.treeview.focus()
        if selected_item == 'separator_row':
            return  # Ignore clicks on the separator row
        values = self.treeview.item(selected_item, 'values')
        
        if values:
            product = values[0]
            trim_dia = values[5]
            selected_flow = values[2]
            bom_code = self.codes[self.pump_models.index(product)]
            #print(product, trim_dia)
            
            try:
                self.frame_result_2.destroy()
            except:
                pass
            master_selection()
#################################################################################            
def model_selection():
    global selected_option
    selected_option = 'Offer'
    select_model.selection()

def series_selection():
    global selected_option
    selected_option = 'Series'
    select_model.selection()
    
def Quit():
    win.destroy()
#################################################################################
def basic_selection():
    global main_frame, counter, selected_option, func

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
pump_win = winConfig(win, "Pump Selection", "Version 6.0 @Sep 2025" )
pump_win.config_window()
util = otherUtil()

frames = []
buttons = []

select_model = ModelSelection(pump_win, master_df, perform_df, data_file, sheet_names['other_sheet'][0], 
                              sheet_names['motor_sheet'][0], sheet_names['cable_sheet'][0])

if __name__ == '__main__':
    basic_selection()
win.mainloop()


# In[2]:


get_ipython().system('jupyter nbconvert --to script pump_selection-Sep25-ver6.0.ipynb')


# In[ ]:


get_ipython().system('del /f pump_selection-Sep25-ver6.0.py & jupyter nbconvert --to script pump_selection-Sep25-ver6.0.ipynb')


# In[ ]:




