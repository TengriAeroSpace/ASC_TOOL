import numpy as np
import pandas as pd
import os as os1
import os.path as os
import xlwings as xw
import time
import warnings
import tkinter as tk
from tkinter import*
from tkinter import filedialog 
# from input_gui_2 import *
from pandas.errors import SettingWithCopyWarning
#
warnings.simplefilter(action="ignore", category=SettingWithCopyWarning)
warnings.filterwarnings("ignore",category=UserWarning)
warnings.filterwarnings("ignore",category=FutureWarning)
warnings.filterwarnings("ignore",category=SettingWithCopyWarning)
os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
# 

def dir_read(common_input_file_location,failure_type,stress_toolbox_sdwch=None):

    dirs = pd.read_excel(common_input_file_location, sheet_name='dir')
    
    filename_all_shell = dirs['address'].iloc[0]
    filename_avg_shell = dirs['address'].iloc[1]
    filename_all_bar = dirs['address'].iloc[2]
    filename_avg_bar = dirs['address'].iloc[3]
    
    
    stress_toolbox_path = dirs['address'].iloc[12]
    output_dir = dirs['address'].iloc[13]
    ritz_batch_exe_dir = dirs['address'].iloc[14]
    stress_toolbox_sdwch = dirs['address'].iloc[15]
    
    all_h5 = dirs['address'].iloc[6]
    avg_asis_h5 = dirs['address'].iloc[7]
    avg_ideal_h5 = dirs['address'].iloc[8]
    scre_h5 = dirs['address'].iloc[9]
    joint_h5 = dirs['address'].iloc[10]
    load_file_format = dirs['format flag'].iloc[0]
    
    # MtrStr : Material Strength
    # BarStr : Bar Strength
    # StrCon : Stress Concentration
    # IrB2D : Interrivet Buckling for Shells
    # IrB1D : Interrivet Buckling for Bars
    # BuckOns : Buckling Onset (Ritz)
    # Crpl : Crippling
    # LocBuck : Local Buckling
    # DaDTS_W : Durability Screening for Web
    # DaDTS_B : Durability Screening for Bar
    
    # UNTCHD : Composite Unnotched Strength
    # ERES : Edge Residual Strength
    # TRES : Transverse Residual Strength
    # COH : Composite Open Hole
    # ILSS : Interlaminar Shear Strength
    
    # SDWCH_E : Sandwich Failures, Element Based
    # SDWCH_P : Sandwich Failures, Panel Based
    
    if  failure_type == 'StrCon' or failure_type == 'IrB2D' or failure_type == 'UNTCHD' or failure_type == 'COH' or failure_type == 'ILSS'  :
        filename = filename_all_shell
        filename_h5 = all_h5
    elif  failure_type == 'IrB1D' or failure_type == 'Crpl':
        filename = filename_all_bar
        filename_h5 = all_h5
    elif failure_type == 'MtrStr' or failure_type == 'BuckOns':
        filename = filename_avg_shell
        filename_h5 = avg_ideal_h5
    elif failure_type == 'ERES' or failure_type == 'TRES' :
        filename = filename_avg_shell
        filename_h5 = avg_asis_h5
    elif failure_type == 'DaDTS_W':
        filename = filename_avg_shell
        filename_h5 = scre_h5
    elif failure_type == 'BarStr' or failure_type == 'LocBuck':
        filename = filename_avg_bar
        filename_h5 = avg_ideal_h5
    elif failure_type == 'DaDTS_B':
        filename = filename_avg_bar
        filename_h5 = scre_h5
    elif failure_type == 'SDWCH_E':
        filename = filename_all_shell
        filename_h5 = all_h5
    elif failure_type == 'SDWCH_P':
        filename = filename_avg_shell
        filename_h5 = avg_asis_h5
        
    return filename,filename_h5,stress_toolbox_path,output_dir,ritz_batch_exe_dir,stress_toolbox_sdwch,load_file_format
    

#%% Failure Types
def failure_types(filename,filename_h5,load_file_format,common_input_file_location,output_dir,stress_toolbox_path,failure_type,loadcase_reduction_flag,stress_toolbox_sdwch=None):
    if failure_type == 'MtrStr':
        df = read_load_csv(filename,filename_h5,load_file_format, failure_type)
        df,df_input = complementary_info(common_input_file_location,df, failure_type)
        rf_table = dataframe_arrangement(output_dir,df,failure_type)
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return rf_table
        # return df,df_input
    elif failure_type == 'DaDTS_W':
        df = read_load_csv(filename,filename_h5,load_file_format, failure_type)
        df,df_input = complementary_info(common_input_file_location,df, failure_type)
        rf_table = dataframe_arrangement(output_dir,df,failure_type)
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return rf_table
    elif failure_type == 'BarStr':
        df = read_load_csv(filename,filename_h5,load_file_format, failure_type)
        df = complementary_info(common_input_file_location,df, failure_type)
        rf_table = dataframe_arrangement(output_dir,df,failure_type)
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return rf_table
    elif failure_type == 'DaDTS_B':
        df = read_load_csv(filename,filename_h5,load_file_format, failure_type)
        df,df_input = complementary_info(common_input_file_location,df, failure_type)
        rf_table = dataframe_arrangement(output_dir,df,failure_type)
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return rf_table
    elif failure_type == 'StrCon':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'IrB2D':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # sized_rows = sizer(stress_toolbox_path,output_dir,df_input,failure_type)
        return df_input
    elif failure_type == 'IrB1D':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # sized_rows = sizer(stress_toolbox_path,output_dir,df_input,failure_type)
        return df_input
    elif failure_type == 'BuckOns':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=True)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'Crpl':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # sized_rows = sizer(stress_toolbox_path,output_dir,df_input,failure_type)
        return df_input
    elif failure_type == 'LocBuck':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'UNTCHD':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input=stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'ERES':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input=stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'TRES':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'COH':
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df,failure_type,loadcase_reduction_flag)
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'SDWCH_E':
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_sdwch)
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df_input,failure_type,loadcase_reduction_flag)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_sdwch,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'SDWCH_P':
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_sdwch)
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df_input,failure_type,loadcase_reduction_flag)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_sdwch,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input
    elif failure_type == 'ILSS':
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_sdwch)
        df = read_load_csv(filename,filename_h5,load_file_format,failure_type)
        df = complementary_info(common_input_file_location,df,failure_type)
        df_input = dataframe_arrangement(output_dir,df,failure_type)
        df_input = loadcase_reduction(df_input,failure_type,loadcase_reduction_flag)
        if len(df_input) != 0:
            df_input = stress_toolbox_bridge(stress_toolbox_sdwch,output_dir,df_input,failure_type,wb,"final analysis")
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return df_input            


#%% Load File Format 
def read_raw_loads(filename,filename_h5,failure_type):

    load_keys_dict = {
        'MtrStr':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'DaDTS_W':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'IrB2D':"ELFORCE_SHELL_COMBINED",
        'StrCon':"ELFORCE_SHELL_COMBINED",
        'BuckOns':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'BarStr':"ELFORCE_BAR_COMBINED_AVERAGE",
        'DaDTS_B':"ELFORCE_BAR_COMBINED_AVERAGE",
        'IrB1D':"ELFORCE_BAR_COMBINED",
        'Crpl':"ELFORCE_BAR_COMBINED",
        'LocBuck':"ELFORCE_BAR_COMBINED_AVERAGE",
        'UNTCHD':"ELFORCE_SHELL_COMBINED",
        'ERES':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'TRES':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'COH':"ELFORCE_SHELL_COMBINED",
        'SDWCH_E':"ELFORCE_SHELL_COMBINED",
        'SDWCH_P':"ELFORCE_SHELL_COMBINED_AVERAGE",
        'ILSS':"ELFORCE_SHELL_COMBINED"
        }
    if load_file_format == 'csv':
        print('Load input type: csv')
        df = pd.read_csv(filename, sep=',')
        if len(df) == 0:
            raise Exception('Load Csv is empty')
        
    elif load_file_format == 'h5':
        print('Load input type: h5')
        
        # delimit filename_h5
        filename_h5_list = filename_h5.split(",")
        if len(filename_h5_list) > 1:
            print("multiple h5 detected")
            df = pd.read_hdf(filename_h5_list[0],load_keys_dict[failure_type])
            if 'Angle Btw Material and Idealized CID' in list(df.columns):
                del df['Angle Btw Material and Idealized CID']
            for i in range(len(filename_h5_list)-1):
                df_inter = pd.read_hdf(filename_h5_list[i+1],load_keys_dict[failure_type])
                if 'Angle Btw Material and Idealized CID' in list(df_inter.columns):
                    del df_inter['Angle Btw Material and Idealized CID']
                df = pd.concat([df,df_inter],axis=0)
        else:
            df = pd.read_hdf(filename_h5,load_keys_dict[failure_type])
        if len(df) == 0:
            raise Exception('Load h5 is empty')

    return df

        
def read_all_for_temp(filename,filename_h5,failure_type):
    load_keys_dict = {
        'MtrStr':"ELFORCE_SHELL_COMBINED",
        'BarStr':"ELFORCE_BAR_COMBINED"
        }
    
    if load_file_format == 'csv':
        print('Load input type: csv')
        df = pd.read_csv(filename, sep=',')
        
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID'})
        df=df.sort_values('Temperature (C)',ascending=False)
        df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        del df['Temperature (C)']
        df = df[['Property ID','Subcase ID','Temperature']]
        if len(df) == 0:
            raise Exception('Load Csv is empty')
        
    elif load_file_format == 'h5':
        print('Load input type: h5')
        
        # delimit filename_h5
        filename_h5_list = filename_h5.split(",")
        if len(filename_h5_list) > 1:
            print("multiple h5 detected")
            df = pd.read_hdf(filename_h5_list[0],load_keys_dict[failure_type])
            if 'Angle Btw Material and Idealized CID' in list(df.columns):
                del df['Angle Btw Material and Idealized CID']
            for i in range(len(filename_h5_list)-1):
                df_inter = pd.read_hdf(filename_h5_list[i+1],load_keys_dict[failure_type])
                if 'Angle Btw Material and Idealized CID' in list(df_inter.columns):
                    del df_inter['Angle Btw Material and Idealized CID']
                df = pd.concat([df,df_inter],axis=0)
        else:
            df = pd.read_hdf(filename_h5,load_keys_dict[failure_type])
            
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID'})
        # df.to_csv(r'Y:\aft\DTA3\DTA4_13_14\01_FRAME_220\asc_tool\debug1.csv')
        df=df.sort_values('Temperature (C)',ascending=False)
        df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        del df['Temperature (C)']
        df = df[['Property ID','Subcase ID','Temperature']]    
        
        if len(df) == 0:
            raise Exception('Load h5 is empty')

    return df

#%% Read Load Csv
def read_load_csv(filename,filename_h5,load_file_format,failure_type,filename_counter=None):
    if failure_type == 'MtrStr':
        print('MtrStr loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        df_temp = read_all_for_temp(filename,filename_h5,failure_type)
        
            
        if 'Subcase_ID' in df.columns:
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average','MX Average':'Mx Average','MY Average':'My Average','MXY Average':'Mxy Average'})
        
        # if 'S Von Mises @Z1' in list(df.columns):
        df['Property ID'] = df['Property ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
        df['Subcase ID']=df['Subcase ID'].astype(int)
        df['Property ID']=df['Property ID'].astype(int)
        df_temp['Subcase ID']=df_temp['Subcase ID'].astype(int)
        df_temp['Property ID']=df_temp['Property ID'].astype(int)
        df = df.merge(df_temp, how='left', on=['Property ID','Subcase ID'])
        
        
        
        df = df[['Property ID',
                 'Nx Average',
                 'Ny Average',
                 'Nxy Average',
                 'Mx Average',
                 'My Average',
                 'Mxy Average',
                 'Subcase ID',
                 'Average Von Mises Z1',
                 'Average Von Mises Z2',
                 'N-Sigma Von Mises Z1',
                 'N-Sigma Von Mises Z2',
                 'Temperature']]
      
        print('MtrStr loads reading finished')
        return df
    elif failure_type == 'DaDTS_W':
        print('DaDTS_W loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        
            
        if 'Subcase_ID' in df.columns:
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average','MX Average':'Mx Average','MY Average':'My Average','MXY Average':'Mxy Average','Panel Average Thickness':'Panel Thickness (mm)'})
        
        # if 'Average Von Mises Z1' in list(df.columns):
        df = df[['Property ID',
                 'Nx Average',
                 'Ny Average',
                 'Nxy Average',
                 'Mx Average',
                 'My Average',
                 'Mxy Average',
                 'Panel Thickness (mm)',
                 'Subcase ID',
                 'Average Von Mises Z1',
                 'Average Von Mises Z2',
                 'N-Sigma Von Mises Z1',
                 'N-Sigma Von Mises Z2']]
        # df['Property ID']=df['Property ID'].str[1:-1].astype(int)
        df['Property ID'] = df['Property ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
        # else:
        #     loads = df[['Nx','Ny','Nxy','Mx','My','Mxy']]
        #     dimensions = df[['Panel Thickness (mm)']]
        #     allowables = []
        #     df_stress = methods(loads,dimensions,allowables,failure_type,'load import') 
        #     df = pd.concat([df[['Property ID',
        #              'Nx Average',
        #              'Ny Average',
        #              'Nxy Average',
        #              'Mx Average',
        #              'My Average',
        #              'Mxy Average',
        #              'Panel Thickness (mm)',
        #              'Subcase ID',]],
        #              df_stress[['Average Von Mises Z1',
        #              'Average Von Mises Z2',
        #              'N-Sigma Von Mises Z1',
        #              'N-Sigma Von Mises Z2']],df[['Temperature (C)']]],axis=1)
        
        print('DaDTS_W loads reading finished')
        return df
    elif failure_type == 'BarStr':
        print('BarStr loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        df_temp = read_all_for_temp(filename,filename_h5,failure_type)
             
        if 'Subcase_ID' in df.columns:
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID'})
        df['Property ID'] = df['Property ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
        df = df.merge(df_temp, how="left", on=['Property ID','Subcase ID'])
        # if 'Max Absolute Axial Stress' in list(df.columns):
        df = df[[
            'Property ID',
            'Subcase ID',
            'Bending Moment A1',
            'Bending Moment A2',
            'Bending Moment B1',
            'Bending Moment B2',
            'Shear Force 1',
            'Shear Force 2',
            'Axial Force',
            'Torque',
            'N-Sigma Von Mises',
            'Average Von Mises',
            'Temperature']]

            
        
        print('BarStr loads reading finished')
        return df
    
    elif failure_type == 'DaDTS_B':
        print('DaDTS_B loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        # if 'Temperature (C)' not in df.columns:
        #     df['Temperature (C)'] = 23
            
        if 'Subcase_ID' in df.columns:
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID'})
        
        # if 'Average Von Mises Z1' in list(df.columns):
        df = df[['Property ID',
                 'Subcase ID',
                 'Bending Moment A1',
                 'Bending Moment A2',
                 'Bending Moment B1',
                 'Bending Moment B2',
                 'Shear Force 1',
                 'Shear Force 2',
                 'Axial Force',
                 'Torque',
                 'N-Sigma Von Mises',
                 'Average Von Mises']]
        # df['Property ID']=df['Property ID'].str[1:-1].astype(int)
        df['Property ID'] = df['Property ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
        print('DaDTS_B loads reading finished')
        return df
    
    
    elif failure_type=='StrCon':
         print('StrCon loads reading started')
         
         df = read_raw_loads(filename,filename_h5,failure_type)
         if 'Temperature (C)' not in df.columns:
             df['Temperature (C)'] = 23        
         if 'Subcase_ID' in df.columns:
             df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                     'MX':'Nx','MY':'Ny','MXY':'Nxy','BMX':'Mx','BMY':'My','BMXY':'Mxy','TX':'Tx','TY':'Ty','Thickness':'Panel Thickness (mm)'})
                 
         df = df[[
                 'Element ID',
                 'Property ID',
                 'Subcase ID',
                 'Nx',
                 'Ny',
                 'Nxy',
                 'Mx',
                 'My',
                 'Mxy',
                 'Tx',
                 'Ty',
                 'Temperature (C)']]      
         df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
         df['Temperature'] = df['Temperature (C)'].round(0)
         
         print('StrCon loads reading finished')
         return df
    elif failure_type=='IrB2D':
        print('IrB2D loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        
        if 'Subcase_ID' in df.columns:
            df = df[['Element_ID',
                     'Property_ID',
                     'Subcase_ID',
                     'MX',
                     'MY']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'MX':'Nx','MY':'Ny'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                 'Element ID',
                 'Property ID',
                 'Subcase ID',
                 'Nx',
                 'Ny']]
            
        if len(df) == 0:
            raise Exception('Load Csv is empty')
        print('IrB2D loads reading finished')
        return df
    elif failure_type=='IrB1D':
        print('IrB1D loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Element_ID',
                'Property_ID',
                'Subcase_ID',
                'AF']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'AF':'Axial Force'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                'Element ID',
                'Property ID',
                'Subcase ID',
                'Axial Force']]
            
        print('IrB1D loads reading finished')
        return df
    elif failure_type=='BuckOns':
        print('BuckOns loads reading started')
        
        df = read_raw_loads(filename,filename_h5,failure_type)
        
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Property_ID',
                'Subcase_ID',
                'NX Average',
                'NY Average',
                'NXY Average',
                'Panel Length X',
                'Panel Length Y',
                'Long Edge St. Thickness',
                'Long Edge St. Width',
                'Short Edge St. Thickness',
                'Short Edge St. Width']]
            # df['Property_ID']=df['Property_ID'].str[1:-1].astype(int)
            df['Property_ID'] = df['Property_ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average'})
            
            # df['Property ID'] = df['Property ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))

            
        elif 'Subcase ID' in df.columns:    
            df = df[[
                'Property ID',
                'Subcase ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Panel Length X',
                'Panel Length Y',
                'Long Edge St. Thickness',
                'Long Edge St. Width',
                'Short Edge St. Thickness',
                'Short Edge St. Width']]
        
        # df_load_controlled = df['']
        df['X web width'] = df.apply(lambda x : x['Long Edge St. Width'] if x['Panel Length X'] > x['Panel Length Y']  else x['Short Edge St. Width'], axis=1)
        df['Y web width'] = df.apply(lambda x : x['Long Edge St. Width'] if x['Panel Length Y'] > x['Panel Length X']  else x['Short Edge St. Width'], axis=1)
        df['X web n1'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length X'] > x['Panel Length Y']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['X web n2'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length X'] > x['Panel Length Y']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['X web n3'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length X'] > x['Panel Length Y']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['X web n4'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length X'] > x['Panel Length Y']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['Y web n1'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length Y'] > x['Panel Length X']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['Y web n2'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length Y'] > x['Panel Length X']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['Y web n3'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length Y'] > x['Panel Length X']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
        df['Y web n4'] = df.apply(lambda x : np.round(x['Long Edge St. Thickness']*10 / 4,0) if x['Panel Length Y'] > x['Panel Length X']  else np.round(x['Short Edge St. Thickness']*10 / 4,0), axis=1)
            
        del df['Panel Length X']
        del df['Panel Length Y']
        del df['Long Edge St. Thickness']
        del df['Long Edge St. Width']
        del df['Short Edge St. Thickness']
        del df['Short Edge St. Width']            
        print('BuckOns loads reading finished')
        return df
    elif failure_type=='Crpl':
        print('Crpl loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Subcase_ID',
                'Element_ID',
                'Property_ID',
                'AF']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'AF':'Axial Force'})
        elif 'Subcase ID' in df.columns:
            df = pd.read_csv(filename, sep=',', usecols=[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Axial Force'],low_memory=False) 
        print('Crpl loads reading finished')
        return df 
    elif failure_type == 'LocBuck':
        print('LocBuck loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Property_ID',
                'Subcase_ID',
                'Axial Force']]
            # df['Property_ID']=df['Property_ID'].str[1:-1].astype(int)
            df['Property_ID'] = df['Property_ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID'})
        elif 'Subcase ID' in df.columns:    
            df = df[[
                'Property ID',
                'Subcase ID',
                'Axial Force']]
        print('LocBuck loads reading finished')
        return df
    elif failure_type == 'UNTCHD':
        print('UNTCHD loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Element_ID',
                'Property_ID',
                'MX',
                'MY',
                'MXY',
                'BMX',
                'BMY',
                'BMXY',
                'Subcase_ID',
                'Temperature (C)']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'MX':'Nx','MY':'Ny','MXY':'Nxy','BMX':'Mx','BMY':'My','BMXY':'Mxy'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                'Element ID',
                'Property ID',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'Subcase ID',
                'Temperature (C)']]
            
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        print('UNTCHD loads reading finished')
        return df
    elif failure_type == 'ERES':
        print('ERES loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Property_ID',
                'NX Average',
                'NY Average',
                'NXY Average',
                'Subcase_ID',
                'Radius of Curvature X',
                'Radius of Curvature Y',
                'Temperature (C)']]
            # df['Property_ID']=df['Property_ID'].str[1:-1].astype(int)
            df['Property_ID'] = df['Property_ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Subcase ID',
                'Radius of Curvature X',
                'Radius of Curvature Y',
                'Temperature (C)']]
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)

        print('ERES loads reading finished')
        return df
    elif failure_type == 'TRES':
        print('TRES loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Property_ID',
                'NX Average',
                'NY Average',
                'NXY Average',
                'MX Average',
                'MY Average',
                'MXY Average',
                'Subcase_ID',
                'Temperature (C)']]
            # df['Property_ID']=df['Property_ID'].str[1:-1].astype(int)
            df['Property_ID'] = df['Property_ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average','MX Average':'Mx Average','MY Average':'My Average','MXY Average':'Mxy Average'})
        elif 'Subcase ID' in df.columns:    
            df = df[[
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Subcase ID',
                'Temperature (C)']]
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        print('TRES loads reading finished')
        return df
    elif failure_type=='COH':
         print('COH loads reading started')
         df = read_raw_loads(filename,filename_h5,failure_type)
         if 'Temperature (C)' not in df.columns:
             df['Temperature (C)'] = 23
         if 'Subcase_ID' in df.columns:
             df = df[[
                 'Element_ID',
                 'Property_ID',
                 'Subcase_ID',
                 'MX',
                 'MY',
                 'MXY',
                 'Temperature (C)']]
             
             df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                     'MX':'Nx','MY':'Ny','MXY':'Nxy'})
         elif 'Subcase ID' in df.columns:
             df = df[[
                 'Element ID',
                 'Property ID',
                 'Subcase ID',
                 'Nx',
                 'Ny',
                 'Nxy',
                 'Temperature (C)']]
             
         df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
         df['Temperature'] = df['Temperature (C)'].round(0)
         print('COH loads reading finished')
         return df
    
    
    elif failure_type == 'SDWCH_E':
        print('SDWCH_E loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Element_ID',
                'Property_ID',
                'Subcase_ID',
                'MX',
                'MY',
                'MXY',
                'BMX',
                'BMY',
                'BMXY',
                'TX',
                'TY',
                'Temperature (C)']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'MX':'Nx','MY':'Ny','MXY':'Nxy','BMX':'Mx','BMY':'My','BMXY':'Mxy','TX':'Tx','TY':'Ty'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                'Element ID',
                'Property ID',
                'Subcase ID',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'Tx',
                'Ty',
                'Temperature (C)']]
            
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        print('SDWCH_E loads reading finished')
        return df
    elif failure_type == 'SDWCH_P':
        print('SDWCH_P loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Property_ID',
                'NX Average',
                'NY Average',
                'NXY Average',
                'MX Average',
                'MY Average',
                'MXY Average',
                'Subcase_ID',
                'Temperature (C)']]
            # df['Property_ID']=df['Property_ID'].str[1:-1].astype(int)
            df['Property_ID'] = df['Property_ID'].apply(lambda x : int(x[1:9]) if len(x)>12  else int(x[1:-1]))
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID',
                                    'NX Average':'Nx Average','NY Average':'Ny Average','NXY Average':'Nxy Average','MX Average':'Mx Average','MY Average':'My Average','MXY Average':'Mxy Average'})
        elif 'Subcase ID' in df.columns:
            df = df[[
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Subcase ID',
                'Temperature (C)']]
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        print('SDWCH_P loads reading finished')
        return df
    elif failure_type == 'ILSS':
        print('ILSS loads reading started')
        df = read_raw_loads(filename,filename_h5,failure_type)
        if 'Temperature (C)' not in df.columns:
            df['Temperature (C)'] = 23
        if 'Subcase_ID' in df.columns:
            df = df[[
                'Element_ID',
                'Property_ID',
                'Subcase_ID',
                'TX',
                'TY',
                'Temperature (C)']]
            df = df.rename(columns={'Subcase_ID':'Subcase ID','Property_ID':'Property ID','Element_ID':'Element ID',
                                    'TX':'Tx','TY':'Ty'})
        elif 'Subcase ID' in df.columns:    
            df = df[[
                'Element ID',
                'Property ID',
                'Subcase ID',
                'Tx',
                'Ty',
                'Temperature (C)']]
        df['Temperature (C)'] = df['Temperature (C)'].fillna(25)
        df['Temperature'] = df['Temperature (C)'].round(0)
        print('ILSS loads reading finished')
        return df

#%% Complementary Info
def complementary_info(common_input_file_location,df,failure_type):
    if failure_type == 'MtrStr':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Material Strength')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'Material','t [mm]']], how='left', on='Property ID')
        df_input2 = pd.read_excel(common_input_file_location, sheet_name='MATERIAL_DATABASE')
        df = df.merge(df_input2[[
            'Temperature',
            'Material','Allowable']], how='left', on=['Material','Temperature'])
        return df, df_input
    elif failure_type == 'DaDTS_W':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Durability Screening Web')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'Material','t [mm]']], how='left', on='Property ID')
        df_input2 = pd.read_excel(common_input_file_location, sheet_name='MATERIAL_DATABASE_DaDT')
        df = df.merge(df_input2[[
            'Material','Allowable']], how='left', on=['Material'])
        return df, df_input
    elif failure_type == 'DaDTS_B':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Durability Screening Bar')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'Material','w','t']], how='left', on='Property ID')
        df_input2 = pd.read_excel(common_input_file_location, sheet_name='MATERIAL_DATABASE_DaDT')
        df = df.merge(df_input2[[
            'Material','Allowable']], how='left', on=['Material'])
        return df, df_input
    elif failure_type == 'BarStr':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Bar Strength')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'Material','w','t']], how='left', on='Property ID')
        df_input2 = pd.read_excel(common_input_file_location, sheet_name='MATERIAL_DATABASE')
        df = df.merge(df_input2[[
            'Temperature',
            'Material','Allowable']], how='left', on=['Material','Temperature'])
        return df
    elif failure_type == 'StrCon':
         df_input = pd.read_excel(common_input_file_location, sheet_name='Open Hole Stress Calculation')
         # if len(df_input) == 0:
         #     raise Exception('ASC Input Excel is empty')
         df_input = df_input.merge(df[[
             'Element ID',
             'Property ID',
             'Subcase ID',
             'Nx',
             'Ny',
             'Nxy',
             'Mx',
             'My',
             'Mxy',
             'Tx',
             'Ty',
             'Temperature']], how='left', on='Property ID')
         df_input2 = pd.read_excel(common_input_file_location, sheet_name='MATERIAL_DATABASE')
         df_input = df_input.merge(df_input2[[
             'Temperature',
             'Material','Allowable']], how='left', on=['Material','Temperature'])    
         return df_input      
    elif failure_type=='IrB2D':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Interrivet Buckling(2D)')
        df_input_metallic = df_input[np.isnan(df_input['n1'])]
        df_input_metallic['n1'] = 10*df_input_metallic['t']
        df_input_metallic['n2'] = 0
        df_input_metallic['n3'] = 0
        df_input_metallic['n4'] = 0
        df_input_composite = df_input[np.isnan(df_input['t'])]
        df_input = pd.concat([df_input_metallic,df_input_composite])
        df_input = df_input[[
            'Property ID',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'Pin Specification',
            'Strength Calculation',
            'Rivet pitch']]
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'Pin Specification',
            'Strength Calculation',
            'Rivet pitch']], how='left', on='Property ID').dropna()
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type=='IrB1D':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Interrivet Buckling(1D)')
        df_input['n1'] = 10*df_input['t']
        df_input['n2'] = 0
        df_input['n3'] = 0
        df_input['n4'] = 0
        df_input = df_input[[
            'Property ID',
            't',
            'w',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Bar profile',
            'Pin Specification',
            'Strength Calculation',
            'Rivet pitch']]
        df_input['Thickness'] = df_input['t'] 
        df_input['Width'] = df_input['w'] 
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'Thickness',
            'Width',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Bar profile',
            'Pin Specification',
            'Strength Calculation',
            'Rivet pitch']])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type=='BuckOns':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Buckling Onset',header=2)
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        
        # match edges, 
        
        # write stiffener w t if definition is selected
        df = df.merge(df_input[[
            'Property ID',
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff'       
            ]])
        df_load_controlled = df[df['n1 wx (ply1)'] == 9999]
        df_input_controlled = df[df['n1 wx (ply1)'] != 9999]
        df_load_controlled['X Web Width (mm)'] = df_load_controlled['X web width']
        df_load_controlled['Y Web Width (mm)'] = df_load_controlled['Y web width']
        df_load_controlled['n1 wx (ply1)'] = df_load_controlled['X web n1']
        df_load_controlled['n2 wx (ply2)'] = df_load_controlled['X web n2']
        df_load_controlled['n3 wx (ply3)'] = df_load_controlled['X web n3']
        df_load_controlled['n4 wx (ply4)'] = df_load_controlled['X web n4']
        df_load_controlled['n1 wy (ply1)'] = df_load_controlled['Y web n1']
        df_load_controlled['n2 wy (ply2)'] = df_load_controlled['Y web n2']
        df_load_controlled['n3 wy (ply3)'] = df_load_controlled['Y web n3']
        df_load_controlled['n4 wy (ply4)'] = df_load_controlled['Y web n4']
        
        df = pd.concat([df_load_controlled,df_input_controlled])
        
        del df['X web width']
        del df['Y web width']
        del df['X web n1']
        del df['X web n2']
        del df['X web n3']
        del df['X web n4']
        del df['Y web n1']
        del df['Y web n2']
        del df['Y web n3']
        del df['Y web n4']
        
        
        df['n1 fx (ply1)'] = df['n1 fx (ply1)'].astype(int)
        df['n2 fx (ply2)'] = df['n2 fx (ply2)'].astype(int)
        df['n3 fx (ply3)'] = df['n3 fx (ply3)'].astype(int)
        df['n4 fx (ply4)'] = df['n4 fx (ply4)'].astype(int)
        df['n1 fy (ply1)'] = df['n1 fy (ply1)'].astype(int)
        df['n2 fy (ply2)'] = df['n2 fy (ply2)'].astype(int)
        df['n3 fy (ply3)'] = df['n3 fy (ply3)'].astype(int)
        df['n4 fy (ply4)'] = df['n4 fy (ply4)'].astype(int)
        df['n1 wx (ply1)'] = df['n1 wx (ply1)'].astype(int)
        df['n2 wx (ply2)'] = df['n2 wx (ply2)'].astype(int)
        df['n3 wx (ply3)'] = df['n3 wx (ply3)'].astype(int)
        df['n4 wx (ply4)'] = df['n4 wx (ply4)'].astype(int)
        df['n1 wy (ply1)'] = df['n1 wy (ply1)'].astype(int)
        df['n2 wy (ply2)'] = df['n2 wy (ply2)'].astype(int)
        df['n3 wy (ply3)'] = df['n3 wy (ply3)'].astype(int)
        df['n4 wy (ply4)'] = df['n4 wy (ply4)'].astype(int)
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type=='Crpl':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Crippling')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df = df.merge(df_input[[
            'Property ID',
            'b1 (mm)',
            't1 (mm)',
            'Material',
            'Bar profile']])
        return df
    elif failure_type=='LocBuck':
        df_input= pd.read_excel(common_input_file_location, sheet_name='Local Buckling')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df=df.merge(df_input[[
            'Property ID',
            'a(mm)',
            'b(mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Bar profile']])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type == 'UNTCHD':
        df_input= pd.read_excel(common_input_file_location, sheet_name='Composite Unnotched Strength')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df=df.merge(df_input[[
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4']])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type == 'ERES':
        df_input= pd.read_excel(common_input_file_location, sheet_name='Composite Edge Residual Str')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df=df.merge(df_input[[
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Curvature']])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type == 'TRES':
        df_input= pd.read_excel(common_input_file_location, sheet_name='Composite Tr. Residual Str')
        # if len(df_input) == 0:
        #     raise Exception('ASC Input Excel is empty')
        df=df.merge(df_input[[
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Elastic Modulus',
            'Panel Width (mm)',
            'Stiffener Flange Width (mm)',
            'Impactor Diameter (mm)',
            'Impactor Material',
            'Impact Energy (J)',
            'Cut-off Dent Depth (mm)'          
            ]])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type == 'COH':
         df_input = pd.read_excel(common_input_file_location, sheet_name='Composite Open Hole Strength')
         # if len(df_input) == 0:
         #     raise Exception('ASC Input Excel is empty')
         df_input = df_input.merge(df[[
             'Element ID',
             'Property ID',
             'Subcase ID',
             'Nx',
             'Ny',
             'Nxy',
             'Temperature']], how='left', on='Property ID') 
         return df_input      
    
    elif failure_type == 'SDWCH_E' or failure_type == 'SDWCH_P':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Sandwich Analysis')
        df=df.merge(df_input[[
            'Property ID',
            'n1',
            'n2',
            'n3',
            'n4',
            'Facesheet Material',
            'Core Material',
            'Core Height',
            'Top facesheet plies',
            'Rx',
            'Ry',
            'Ramp radius A',
            'Ramp radius C',
            'Ramp Angle',
            'Ramp Location',
            'Panel Width',
            'Stiffener Flange Width',
            'Impactor Diameter',
            'Impact Energy',
            'Cut-off Dent Depth',
            'Ribbon Direction'
            ]])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df
    elif failure_type == 'ILSS':
        df_input = pd.read_excel(common_input_file_location, sheet_name='Interlaminar Shear Strength')
        df=df.merge(df_input[[
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4'
            ]])
        df['n1'] = df['n1'].astype(int)
        df['n2'] = df['n2'].astype(int)
        df['n3'] = df['n3'].astype(int)
        df['n4'] = df['n4'].astype(int)
        return df        
        
        
#%% Dataframe Arrangement    
def dataframe_arrangement(output_dir,df,failure_type,filename_counter=None,analysis_type=None):
    if failure_type=='MtrStr':
        
        if analysis_type == "detailed sizing":
            ns1_ratio =  df['Average Von Mises Z1'].astype(float) / df['N-Sigma Von Mises Z1'].astype(float)
            ns2_ratio =  df['Average Von Mises Z2'].astype(float) / df['N-Sigma Von Mises Z2'].astype(float)
            del df['Average Von Mises Z1']
            del df['Average Von Mises Z2']
            del df['N-Sigma Von Mises Z1']
            del df['N-Sigma Von Mises Z2']
            del df['RF Average Von Mises Z1']
            del df['RF Average Von Mises Z2']
            del df['RF N-Sigma Von Mises Z1']
            del df['RF N-Sigma Von Mises Z2']
            del df['RF_Most_Critical']
            
            loads = df[['Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average']]
            dimensions = df[['t [mm]']]
            allowables = df[['Allowable']]
            df_stress =  methods(loads,dimensions,allowables,failure_type,'load import',ns1_ratio,ns2_ratio)  
            df = pd.concat([df,df_stress],axis=1)
        
        if analysis_type != "detailed sizing":
            
            ns1_ratio =  df['Average Von Mises Z1'].astype(float) / df['N-Sigma Von Mises Z1'].astype(float)
            ns2_ratio =  df['Average Von Mises Z2'].astype(float) /df['N-Sigma Von Mises Z2'].astype(float)
            del df['Average Von Mises Z1']
            del df['Average Von Mises Z2']
            del df['N-Sigma Von Mises Z1']
            del df['N-Sigma Von Mises Z2']
            
            loads = df[['Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average']]
            dimensions = df[['t [mm]']]
            allowables = df[['Allowable']]
            df_stress =  methods(loads,dimensions,allowables,failure_type,'load import',ns1_ratio,ns2_ratio)  
            df = pd.concat([df,df_stress],axis=1)
        
        final_df = df.sort_values('RF_Most_Critical',ascending=True)
        final_df = final_df.drop_duplicates(subset=['Property ID','Subcase ID'])
        print('MtrStr is solved')
        
        
            
        
        if analysis_type == "detailed sizing":
            output = output_dir + '/Material_Strength_Final_RF_Check.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                't [mm]',
                'Material',
                'Allowable',
                'Temperature',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical']]
            final_df.to_csv(output, encoding='utf-8', index=False)
        else:
            output = output_dir + '/Material_Strength.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                't [mm]',
                'Material',
                'Allowable',
                'Temperature',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical']]
            final_df = final_df[final_df['Allowable'].notna()]
            final_df.to_csv(output, encoding='utf-8', index=False)
        return final_df
    elif failure_type=='DaDTS_W':
        
        if analysis_type == "detailed sizing":
            ns1_ratio =  df['Average Von Mises Z1'].astype(float) / df['N-Sigma Von Mises Z1'].astype(float)
            ns2_ratio =  df['Average Von Mises Z2'].astype(float) / df['N-Sigma Von Mises Z2'].astype(float)
            del df['Average Von Mises Z1']
            del df['Average Von Mises Z2']
            del df['N-Sigma Von Mises Z1']
            del df['N-Sigma Von Mises Z2']
            del df['RF Average Von Mises Z1']
            del df['RF Average Von Mises Z2']
            del df['RF N-Sigma Von Mises Z1']
            del df['RF N-Sigma Von Mises Z2']
            del df['RF_Most_Critical']
            
            loads = df[['Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average']]
            dimensions = df[['Panel Thickness (mm)']]
            allowables = df[['Allowable']]
            df_stress =  methods(loads,dimensions,allowables,failure_type,'load import',ns1_ratio,ns2_ratio)  
            df = pd.concat([df,df_stress],axis=1)
        
        if analysis_type != "detailed sizing":
            
            ns1_ratio =  df['Average Von Mises Z1'].astype(float) / df['N-Sigma Von Mises Z1'].astype(float)
            ns2_ratio =  df['Average Von Mises Z2'].astype(float) /df['N-Sigma Von Mises Z2'].astype(float)
            del df['Average Von Mises Z1']
            del df['Average Von Mises Z2']
            del df['N-Sigma Von Mises Z1']
            del df['N-Sigma Von Mises Z2']
            
            loads = df[['Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average']]
            dimensions = df[['t [mm]']]
            allowables = df[['Allowable']]
            df_stress =  methods(loads,dimensions,allowables,failure_type,'load import',ns1_ratio,ns2_ratio)  
            df = pd.concat([df,df_stress],axis=1)
        
        final_df = df.sort_values('RF_Most_Critical',ascending=True)
        final_df = final_df.drop_duplicates(subset=['Property ID','Subcase ID'])
        print('DaDTS_W is solved')
        
        
        if analysis_type == "detailed sizing":
            output = output_dir + '/Durability_Screening_Web_Final_RF_Check.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Panel Thickness (mm)',
                'Material',
                'Allowable',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical']]
            final_df = final_df[final_df['Allowable'].notna()]
            final_df.to_csv(output, encoding='utf-8', header=[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Panel Thickness (mm)',
                'Material',
                'Allowable',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical'], index=False)
        else:
            output = output_dir + '/Durability_Screening_Web.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Panel Thickness (mm)',
                'Material',
                'Allowable',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical']]
            final_df = final_df[final_df['Allowable'].notna()]
            final_df.to_csv(output, encoding='utf-8', header=[
                'Subcase ID',
                'Property ID',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'Panel Thickness (mm)',
                'Material',
                'Allowable',
                'Average Von Mises Z1',
                'Average Von Mises Z2',
                'N-Sigma Von Mises Z1',
                'N-Sigma Von Mises Z2',
                'RF Average Von Mises Z1',
                'RF Average Von Mises Z2',
                'RF N-Sigma Von Mises Z1',
                'RF N-Sigma Von Mises Z2',
                'RF_Most_Critical'], index=False)
        return final_df
    elif failure_type=='BarStr':
        if analysis_type == "detailed sizing":
            del df['RF Average Von Mises']
            del df['RF N-Sigma Von Mises']
            del df['RF_Most_Critical']
            
        df = df.rename(columns={'Average Von Mises':'Org. Avg. Von Mises'})
        df = df.rename(columns={'N-Sigma Von Mises':'Org. NS. Von Mises'})
            
        loads = df[['Axial Force','Bending Moment A1','Bending Moment A2','Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Torque']]
        df = df.rename(columns={'t':'Dimension 1'})
        df = df.rename(columns={'w':'Dimension 2'})
        dimensions = df[['Dimension 1','Dimension 2']]
        dim1 = df['Dimension 1'].astype(float)
        dim2 = df['Dimension 2'].astype(float)
        df['Area'] = dim1*dim2
        allowables = ""
        ns_ratio = df['Org. NS. Von Mises']/df['Org. Avg. Von Mises']
        df_stress = methods(loads,dimensions,allowables,failure_type,'load import',ns_ratio) 
        df = pd.concat([df,df_stress],axis=1)
        
        
        df['RF Average Von Mises'] = df['Allowable'] / df['Average Von Mises']
        df['RF N-Sigma Von Mises'] = df['Allowable'] / df['N-Sigma Von Mises']
        
        
        df['RF_Most_Critical'] = df[[
            'RF Average Von Mises',
            'RF N-Sigma Von Mises']].abs().min(axis=1)
        
        final_df = df.sort_values('RF_Most_Critical',ascending=True)
        final_df = final_df.drop_duplicates(subset=['Property ID','Subcase ID'])
        final_df = final_df[final_df['RF_Most_Critical'].notna()]
        print('BarStr is solved')
        if analysis_type == "detailed sizing":
            output = output_dir + '/Bar_Strength_Final_RF_Check.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Material',
                'Allowable',
                'Temperature',
                'Bending Moment A1',
                'Bending Moment A2',
                'Bending Moment B1',
                'Bending Moment B2',
                'Shear Force 1',
                'Shear Force 2',
                'Axial Force',
                'Torque',
                'Dimension 1',
                'Dimension 2',
                'Area',
                'Average Von Mises',
                'N-Sigma Von Mises',
                'RF Average Von Mises',
                'RF N-Sigma Von Mises',
                'RF_Most_Critical']]
            final_df.to_csv(output, encoding='utf-8',index=False)
        else:
            output = output_dir + '/Bar_Strength.csv'
            final_df = final_df[[
                'Subcase ID',
                'Property ID',
                'Material',
                'Allowable',
                'Temperature',
                'Bending Moment A1',
                'Bending Moment A2',
                'Bending Moment B1',
                'Bending Moment B2',
                'Shear Force 1',
                'Shear Force 2',
                'Axial Force',
                'Torque',
                'Dimension 1',
                'Dimension 2',
                'Area',
                'Average Von Mises',
                'N-Sigma Von Mises',
                'RF Average Von Mises',
                'RF N-Sigma Von Mises',
                'RF_Most_Critical']]
            final_df.to_csv(output, encoding='utf-8',index=False)
        return final_df
    
    elif failure_type=='DaDTS_B':
        if analysis_type == "detailed sizing":
            del df['RF Average Von Mises']
            del df['RF N-Sigma Von Mises']
            del df['RF_Most_Critical']
            
        df = df.rename(columns={'Average Von Mises':'Org. Avg. Von Mises'})
        df = df.rename(columns={'N-Sigma Von Mises':'Org. NS. Von Mises'})
        
        loads = df[['Axial Force','Bending Moment A1','Bending Moment A2','Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Torque']]
        df = df.rename(columns={'t':'Dimension 1'})
        df = df.rename(columns={'w':'Dimension 2'})
        dimensions = df[['Dimension 1','Dimension 2']]
        dim1 = df['Dimension 1'].astype(float)
        dim2 = df['Dimension 2'].astype(float)
        df['Area'] = dim1*dim2
        allowables = ""
        ns_ratio = df['Org. NS. Von Mises'] / df['Org. Avg. Von Mises']
        df_stress = methods(loads,dimensions,allowables,failure_type,'load import',ns_ratio) 
        df = pd.concat([df,df_stress],axis=1)
        
        
        
        df['RF Average Von Mises'] = df['Allowable'] / df['Average Von Mises']
        df['RF N-Sigma Von Mises'] = df['Allowable'] / df['N-Sigma Von Mises']
        df['RF_Most_Critical'] = df[[
            'RF Average Von Mises',
            'RF N-Sigma Von Mises']].abs().min(axis=1)
        
        
        final_df = df.sort_values('RF_Most_Critical',ascending=True)
        final_df = final_df.drop_duplicates(subset=['Property ID','Subcase ID'])
        print('DaDTS_B is solved')
        
        if analysis_type == "detailed sizing":
            output = output_dir + '/Durability_Screening_Bar_Final_RF_Check.csv'
            final_df = final_df[[
                'Property ID',
                'Subcase ID',
                'Dimension 2',
                'Dimension 1',
                'Bending Moment A1',
                'Bending Moment A2',
                'Bending Moment B1',
                'Bending Moment B2',
                'Shear Force 1',
                'Shear Force 2',
                'Axial Force',
                'Torque',
                'Allowable',
                'N-Sigma Von Mises',
                'Average Von Mises',
                'RF Average Von Mises',
                'RF N-Sigma Von Mises',
                'RF_Most_Critical']]
            final_df = final_df[final_df['Allowable'].notna()]
            final_df.to_csv(output, encoding='utf-8', index=False)
            
        else:    
            output = output_dir + '/Durability_Screening_Bar.csv'
            final_df = final_df[[
                'Property ID',
                'Subcase ID',
                'Dimension 2',
                'Dimension 1',
                'Bending Moment A1',
                'Bending Moment A2',
                'Bending Moment B1',
                'Bending Moment B2',
                'Shear Force 1',
                'Shear Force 2',
                'Axial Force',
                'Torque',
                'Allowable',
                'N-Sigma Von Mises',
                'Average Von Mises',
                'RF Average Von Mises',
                'RF N-Sigma Von Mises',
                'RF_Most_Critical']]
            final_df = final_df[final_df['Allowable'].notna()]
            final_df.to_csv(output, encoding='utf-8', index=False)
        return final_df
    
    
    elif failure_type=='StrCon':
        if analysis_type == "detailed sizing":
            del df['Sx']
            del df['Sy']
            del df['Sxy']
            del df['Kt']
            del df['Peak Stress']
            del df['RF']
        loads = df[['Nx','Ny','Nxy','Mx','My','Mxy']]
        df = df.rename(columns={'t':'Panel Thickness (mm)'})
        dimensions = df[['Panel Thickness (mm)']]
        allowables = ""
        df_stress = methods(loads,dimensions,allowables,failure_type,'load import')
        df = pd.concat([df,df_stress],axis=1)
        df = df.rename(columns={'Panel Thickness (mm)':'t'})
        df['Von_Misses_Max'] = df[[
            'S Von Mises @Z1','S Von Mises @Z2']].abs().max(axis=1)
        df['Principal_Max'] = df[[
            'S Max Principal @Z1','S Max Principal @Z2','S Min Principal @Z1','S Min Principal @Z2']].abs().max(axis=1)
        
        sxz1 = range(len(df['Principal_Max'].tolist()))
        Z_decision = np.empty([len(df['Principal_Max'].tolist()),3])
        for i1 in sxz1:
            if np.abs(df['S Max Principal @Z1'].iloc[i1]) == df['Principal_Max'].iloc[i1] or np.abs(df['S Min Principal @Z1'].iloc[i1]) == df['Principal_Max'].iloc[i1]:
                Z_decision[i1,0] = df['Sx @Z1'].iloc[i1]
                Z_decision[i1,1] = df['Sy @Z1'].iloc[i1]
                Z_decision[i1,2] = df['Sxy @Z1'].iloc[i1]
                
            elif np.abs(df['S Max Principal @Z2'].iloc[i1]) == df['Principal_Max'].iloc[i1] or np.abs(df['S Min Principal @Z2'].iloc[i1]) == df['Principal_Max'].iloc[i1]:
                Z_decision[i1,0] = df['Sx @Z2'].iloc[i1]
                Z_decision[i1,1] = df['Sy @Z2'].iloc[i1]
                Z_decision[i1,2] = df['Sxy @Z2'].iloc[i1]    
                
        Z_decision_df = pd.DataFrame(Z_decision,columns=['Sx','Sy','Sxy'])     
        df = df.reset_index(drop=True)
        df=pd.concat([df,Z_decision_df],axis=1)
        # df['t_ratio'] = df['Panel Thickness (mm)'] / df['t']     
        
        # df['Sx'] = df['Sx'] * df['t_ratio']
        # df['Sy'] = df['Sy'] * df['t_ratio']
        # df['Sxy'] = df['Sxy'] * df['t_ratio']
        # output = 'Stress_Concentration_Load_Database.csv'
        df = df[['Element ID',
        'Property ID',
        'Subcase ID',
        'Nx',
        'Ny',
        'Nxy',
        'Mx',
        'My',
        'Mxy',
        'Tx',
        'Ty',
        't',
        'Sx @Z1',
        'Sy @Z1',
        'Sxy @Z1',
        'Sx @Z2',
        'Sy @Z2',
        'Sxy @Z2',
        'S Von Mises @Z1',
        'S Von Mises @Z2',
        'S Max Principal @Z1',
        'S Max Principal @Z2',
        'S Min Principal @Z1',
        'S Min Principal @Z2',
        'Temperature',
        'Von_Misses_Max',
        'Principal_Max',
        'Sx',
        'Sy',
        'Sxy',
        'Hole Geometry',
        'Material',
        'Length',
        'Width',
        'Dhole',
        'Dhole 2',
        'Hc / angle',
        'Allowable'
        ]]
        return df
    elif failure_type=='IrB2D':
        # df['Pin Specification'] = 'HST 756'
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        df['aoff'] = 0
        # df['Rivet pitch'] = 50
        # df['Strength Calculation'] = 'Head side'
        output = '2D_Interrivet_Buckling.csv'
        df['Applied Load [N/mm]'] = np.where(df['Nx']<df['Ny'],df['Nx'],df['Ny'])
        df = df[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Applied Load [N/mm]'
            ]]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='IrB1D':
        df['Nx'] = df['Axial Force'] / df['Width']
        df_single_sided = df[df['Bar profile'] == 'Single sided']
        df_double_sided = df[df['Bar profile'] == 'Double sided']
        df_double_sided['Nx'] = df_double_sided['Nx'] / 2
        df_double_sided['Width'] = df_double_sided['Width'] / 2
        df = pd.concat([df_single_sided,df_double_sided],axis=0)
        # df['Pin Specification'] = 'NAS1151E-1158E'
        # df['Strength Calculation'] = 'Tail side'
        # df['Rivet pitch'] = 50
        df['aoff'] = 0
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        output = '1D_Interrivet_Buckling.csv'
        df = df[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Thickness',
            'Width',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Nx',
            'Axial Force']]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='BuckOns':
        df['NxU'] = df['Nx Average']
        df['NxL'] = df['Nx Average']
        df['NyU'] = df['Ny Average']
        df['NyL'] = df['Ny Average']
        df['Nxy'] = df['Nxy Average']
        final_df = df[[
            'Property ID',
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',  
            'Subcase ID',
            'NxU',
            'NxL',
            'NyU',
            'NyL',
            'Nxy',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff'
            ]]
        return final_df
    elif failure_type=='Crpl':
        df['Axial Force'] = df['Axial Force'] 
        df['Section'] = 'Single Flange'
        df['Type'] = 'Machined/Extrusion'
        df['b2 (mm)'] = 0
        df['b3 (mm)'] = 0
        df['b4 (mm)'] = 0
        df['b5 (mm)'] = 0
        df['t2 (mm)'] = 0
        df['t3 (mm)'] = 0
        df['t4 (mm)'] = 0
        df['t5 (mm)'] = 0
        df['Allowable basis'] = 'B'
        df['R (mm)'] = 0
        
        df_single_sided = df[df['Bar profile'] == 'Single sided']
        df_double_sided = df[df['Bar profile'] == 'Double sided']
        df_double_sided['Axial Force'] = df_double_sided['Axial Force'] / 2
        df_double_sided['b1 (mm)'] = df_double_sided['b1 (mm)'] / 2
        df = pd.concat([df_single_sided,df_double_sided],axis=0)
        output = 'Bar_Crippling.csv'
        final_df = df[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'Section',
            'Type',
            'b1 (mm)',
            'b2 (mm)',
            'b3 (mm)',
            'b4 (mm)',
            'b5 (mm)',
            't1 (mm)',
            't2 (mm)',
            't3 (mm)',
            't4 (mm)',
            't5 (mm)',
            'R (mm)',
            'Allowable basis',
            'Axial Force']]
        final_df = final_df.reset_index(drop=True)
        return final_df
    elif failure_type=='LocBuck':
        df['Nx, flange (N/mm)']=df['Axial Force']/df['b(mm)']
        df['Unloaded edges']='One Edge Free / Other SS'
        df['Loaded Edge']='Simply Supported'
        df['Nx, web (N/mm)']=0
        df['Transverse Shear Effect']='NO'
        df['Stiffener Type']='T or Integral Section Web'
        df['Web Height']='50'
        df['Material 2']='Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) '
        df['Axial Load on Section']=df['Axial Force']
        df['n1.1']=4
        df['n1.2']=4
        df['n1.3']=4
        df['n1.4']=4
        df_single_sided = df[df['Bar profile'] == 'Single sided']
        df_double_sided = df[df['Bar profile'] == 'Double sided']
        df_double_sided['Nx, flange (N/mm)'] = df_double_sided['Nx, flange (N/mm)'] / 2
        df_double_sided['b(mm)'] = df_double_sided['b(mm)'] / 2
        df = pd.concat([df_single_sided,df_double_sided],axis=0)
        output = 'Bar_Local_Buckling.csv'
        final_df = df[[
            'Subcase ID',
            'Property ID',
            'Unloaded edges',
            'Loaded Edge',
            'a(mm)',
            'b(mm)',
            'Nx, flange (N/mm)',
            'Nx, web (N/mm)',
            'Transverse Shear Effect',
            'Stiffener Type',
            'Web Height',
            'Material',
            'Material 2',
            'n1',
            'n2',
            'n3',
            'n4',
            'n1.1',
            'n1.2',
            'n1.3',
            'n1.4',
            'Axial Load on Section']]
        final_df = final_df.reset_index(drop=True)
        return final_df
    elif failure_type=='UNTCHD':
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        df['aoff'] = 0
        df['Environment'] = 'HW'
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        output = 'Composite_Unnotched_Strength.csv'
        df = df[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy']]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='ERES':
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        df['aoff'] = 0
        df['Environment'] = 'HW'
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        df['Curvature'] = np.where(df['Curvature'] == 0, 1e7, df['Curvature'])
        output = 'Composite_Edge_Residual_Strength.csv'
        df = df[[
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Curvature',
            'Nx Average',
            'Ny Average',
            'Nxy Average']]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='TRES':
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        df['aoff'] = 0
        df['Environment'] = 'HW'
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        output = 'Composite_Transverse_Residual_Strength.csv'
        df = df[[
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Elastic Modulus',
            'Panel Width (mm)',
            'Stiffener Flange Width (mm)',
            'Impactor Diameter (mm)',
            'Impactor Material',
            'Impact Energy (J)',
            'Cut-off Dent Depth (mm)',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'Mx Average',
            'My Average',
            'Mxy Average'
            ]]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='COH':
        df['ply_angle1'] = 0
        df['ply_angle2'] = 45
        df['ply_angle3'] = -45
        df['ply_angle4'] = 90
        df['aoff'] = 0
        df['Environment'] = 'HW'
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        df = df[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Hole Geometry',
            'Temperature',
            'Environment',
            'Length',
            'Width',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Nx',
            'Ny',
            'Nxy'
            ]]
        df = df.reset_index(drop=True)
        return df

    elif failure_type=='SDWCH_E':
        
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        df['Ramp Direction'] = 'Nx'
        df['Environment'] = 'HW'
        df = df[[
            'Element ID',
            'Property ID',
            'Subcase ID',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            'Ramp Direction',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Facesheet Material',
            'Core Material',
            'Core Height',
            'Top facesheet plies',
            'Rx',
            'Ry',
            'Ramp radius A',
            'Ramp radius C',
            'Ramp Angle',
            'Ramp Location',
            'Panel Width',
            'Stiffener Flange Width',
            'Impactor Diameter',
            'Impact Energy',
            'Cut-off Dent Depth',
            'Ribbon Direction'
            ]]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='SDWCH_P':    
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        df['Ramp Direction'] = 'Nx'
        df['Environment'] = 'HW'
        df = df[[
            'Property ID',
            'Subcase ID',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'Mx Average',
            'My Average',
            'Mxy Average',
            'Ramp Direction',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Facesheet Material',
            'Core Material',
            'Core Height',
            'Top facesheet plies',
            'Rx',
            'Ry',
            'Ramp radius A',
            'Ramp radius C',
            'Ramp Angle',
            'Ramp Location',
            'Panel Width',
            'Stiffener Flange Width',
            'Impactor Diameter',
            'Impact Energy',
            'Cut-off Dent Depth',
            'Ribbon Direction'
            ]]
        df = df.reset_index(drop=True)
        return df
    elif failure_type=='ILSS':    
        df['Temperature'] = np.where(df['Temperature'] > 130, 130, df['Temperature'])
        df['Temperature'] = np.where(df['Temperature'] < -55, -55, df['Temperature'])
        df['Environment'] = 'HW'
        df = df[[
            'Element ID',
            'Property ID',
            'Subcase ID',
            'Tx',
            'Ty',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material'
            ]]
        df = df.reset_index(drop=True)
        return df        
         
    
    
#%% Environment & B-basis KDF
def c_env_bv(df,mode):
    if mode == 'BOLT-PULL-THROUGH':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.0,0.950,0.893,0.850,0.750,0.735,0.720,0.650]
        c_b = 0.81
    elif mode == 'UNNOTCHED TENSION':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.0,1.0,1.0,1.0,1.0,0.975,0.950,0.920]
        c_b = 0.85
    elif mode == 'UNNOTCHED COMPRESSION':    
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.828,0.700,0.660,0.635,0.610,0.560]
        c_b = 0.75
    elif mode == 'CAI':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.960,0.930,0.900,0.835,0.770,0.730]
        c_b = 0.87
    elif mode == 'CAI EDGE':
        xp_temp= [-55,23,50,70,90,100,110,130]
        fp_kdf = [1.000,1.000,0.960,0.930,0.900,0.835,0.770,0.730]
        c_b = 0.85
        
        
    df['c_env']=np.interp(df['Temperature'],xp_temp,fp_kdf)

    df['c_b'] = c_b
    return df


#%% Loadcase Reduction  
def loadcase_reduction(df,failure_type,loadcase_reduction_flag):
    if loadcase_reduction_flag == 1:
        if failure_type=='StrCon':
            # df = df.sort_values('Principal_Max', ascending=False)
            metric01 = df.sort_values('Sx', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Sy', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Sxy', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Sx', ascending=True)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            metric05 = df.sort_values('Sy', ascending= True)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            metric06 = df.sort_values('Sxy', ascending= True)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            metric07 = df.sort_values('Principal_Max', ascending= False)
            metric07 = metric07.drop_duplicates(subset='Property ID')
            metric08 = df.sort_values('Principal_Max', ascending= True)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            metric09 = df.sort_values('Von_Misses_Max', ascending= False)
            metric09 = metric09.drop_duplicates(subset='Property ID')
            metric10 = df.sort_values('Von_Misses_Max', ascending= True)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10]
            df = pd.concat(pd_list,axis= 0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='IrB2D':
            Nx_min_metric = df.sort_values('Applied Load [N/mm]',ascending=True)
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            df = Nx_min_metric
            return df
        elif failure_type=='IrB1D':
            df = df.sort_values('Axial Force')
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='BuckOns':
            metric01 = df.sort_values('Nx Average', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Ny Average', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Nx Average')
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Ny Average')
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = df['Nxy Average'].abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            df['metric07'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric07 = df.sort_values('metric07', ascending= False)
            metric07 = metric07.drop_duplicates(subset='Property ID')
            df['metric08'] = (2 * df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric08 = df.sort_values('metric08', ascending= False)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            df['metric09'] = (df['Nx Average'] ** 2 + 2 * df['Ny Average'] ** 2) ** 0.5
            metric09 = df.sort_values('metric09', ascending= False)
            metric09 = metric09.drop_duplicates(subset='Property ID')
            df['metric10'] = (2 * df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + 2 * df['Nxy Average'].abs()
            metric10 = df.sort_values('metric10', ascending= False)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            df['metric11'] = (df['Nx Average'] ** 2 + 2 * df['Ny Average'] ** 2) ** 0.5 + 2 * df['Nxy Average'].abs()
            metric11 = df.sort_values('metric11', ascending= False)
            metric11 = metric11.drop_duplicates(subset='Property ID')
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10,
                metric11]
            df = pd.concat(pd_list,axis= 0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='Crpl':
            
            metric1 = df.sort_values('Axial Force', ascending=False)
            metric1 = metric1.drop_duplicates(subset='Property ID')
            metric2 = df.sort_values('Axial Force', ascending=True)
            metric2 = metric2.drop_duplicates(subset='Property ID')
            pd_list = [
                metric1,
                metric2]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='LocBuck':
            
            metric1=df.sort_values("Axial Force",ascending=False)
            metric1=metric1.drop_duplicates(subset="Property ID")
            metric2=df.sort_values("Axial Force",ascending=True)
            metric2=metric2.drop_duplicates(subset="Property ID")
            pd_list=[metric1,metric2]
            df=pd.concat(pd_list,axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df    
        elif failure_type=='UNTCHD':
            # df_tension = c_env_bv(df,'UNNOTCHED TENSION')
            # C_capt_tension = df_tension['c_env']*df_tension['c_b']
            df = c_env_bv(df,'UNNOTCHED COMPRESSION')
            df['C_capt_compression'] = df['c_env']*df['c_b']
                 
            df['VonMisesMetric'] = (df['Nx'] ** 2 + df['Ny'] ** 2 - df['Nx'] * df['Ny'] + 3 * df['Nxy'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            
            df['Sp1Major1'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            
            
            df['Sp1Minor1'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            
            Nxy_min_metric = df.sort_values('Nxy')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            df['metric01'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + df['Nxy'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            
            Mx_min_metric = df.sort_values('Mx')
            Mx_min_metric = Mx_min_metric.drop_duplicates(subset='Property ID')
            Mx_max_metric = df.sort_values('Mx', ascending= False)
            Mx_max_metric = Mx_max_metric.drop_duplicates(subset='Property ID')
            
            My_min_metric = df.sort_values('My')
            My_min_metric = My_min_metric.drop_duplicates(subset='Property ID')
            My_max_metric = df.sort_values('My', ascending= False)
            My_max_metric = My_max_metric.drop_duplicates(subset='Property ID')
            
            Mxy_min_metric = df.sort_values('Mxy')
            Mxy_min_metric = Mxy_min_metric.drop_duplicates(subset='Property ID')
            Mxy_max_metric = df.sort_values('Mxy', ascending= False)
            Mxy_max_metric = Mxy_max_metric.drop_duplicates(subset='Property ID')
            
            
            # COMPRESSION
            df['VonMisesMetric_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2 - df['Nx'] * df['Ny'] + 3 * df['Nxy'] ** 2) ** 0.5)*df['C_capt_compression']
            VM_metric_comp = df.sort_values('VonMisesMetric_comp',ascending= False)
            VM_metric_comp = VM_metric_comp.drop_duplicates(subset='Property ID')
            
            # df['Sp1Major_comp'] = (df_join[[(df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5,
            #                       (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5]].max(axis=1))*df['C_capt_compression']
            
            df['Sp1Major1_comp'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major2_comp'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Major_comp'] = df[['Sp1Major1_comp','Sp1Major2_comp']].max(axis=1) * df['C_capt_compression']
            
            Sp1Major_comp = df.sort_values('Sp1Major_comp',ascending= False)
            Sp1Major_comp = Sp1Major_comp.drop_duplicates(subset='Property ID')
            
            df['Sp1Minor1_comp'] = (df['Nx'] + df['Ny']) / 2 + (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor2_comp'] = (df['Nx'] + df['Ny']) / 2 - (((df['Nx'] - df['Ny']) / 2) ** 2 + df['Nxy'] ** 2) ** 0.5
            df['Sp1Minor_comp'] = df[['Sp1Minor1_comp','Sp1Minor2_comp']].max(axis=1) * df['C_capt_compression']
            
            Sp1Minor_comp = df.sort_values('Sp1Minor_comp',ascending= False)
            Sp1Minor_comp = Sp1Minor_comp.drop_duplicates(subset='Property ID')
            
            Nxy_min_metric_comp = df.sort_values('Nxy')
            Nxy_min_metric_comp = Nxy_min_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric_comp = df.sort_values('Nxy', ascending=False)
            Nxy_max_metric_comp = Nxy_max_metric.drop_duplicates(subset='Property ID')
            df['metric01_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5)*df['C_capt_compression']
            metric01_comp = df.sort_values('metric01_comp', ascending= False)
            metric01_comp = metric01_comp.drop_duplicates(subset='Property ID')
            df['metric02_comp'] = ((df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + df['Nxy'].abs())*df['C_capt_compression']
            metric02_comp = df.sort_values('metric02_comp', ascending= False)
            metric02_comp = metric02_comp.drop_duplicates(subset='Property ID')
            df['metric03_comp'] = ((2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 )*df['C_capt_compression']
            metric03_comp = df.sort_values('metric03_comp', ascending= False)
            metric03_comp = metric03_comp.drop_duplicates(subset='Property ID')
            df['metric04_comp'] = ((df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 )*df['C_capt_compression']
            metric04_comp = df.sort_values('metric04_comp', ascending= False)
            metric04_comp = metric04_comp.drop_duplicates(subset='Property ID')
            df['metric05_comp'] = ((2*df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs())*df['C_capt_compression']
            metric05_comp = df.sort_values('metric05_comp', ascending= False)
            metric05_comp = metric05_comp.drop_duplicates(subset='Property ID')
            df['metric06_comp'] = ((df['Nx'] ** 2 + 2*df['Ny'] ** 2) ** 0.5 + (2*df['Nxy']).abs())*df['C_capt_compression']
            metric06_comp = df.sort_values('metric06_comp', ascending= False)
            metric06_comp = metric06_comp.drop_duplicates(subset='Property ID')
            
            
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                VM_metric_comp,
                Sp1Major_comp,
                Sp1Minor_comp,
                Nxy_min_metric_comp,
                Nxy_max_metric_comp,
                metric01_comp,
                metric02_comp,
                metric03_comp,
                metric04_comp,
                metric05_comp,
                metric06_comp,
                Mx_min_metric,
                Mx_max_metric,
                My_min_metric,
                My_max_metric,
                Mxy_min_metric,
                Mxy_max_metric]
            df = pd.concat(pd_list, axis=0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            
            
            return df
        elif failure_type=='ERES':
            
            df = c_env_bv(df,'CAI EDGE')
            df['C_capt_compression'] = df['c_env']*df['c_b']
                 
            df['VonMisesMetric'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            
            df['Sp1Major1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            
            
            df['Sp1Minor1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            
            df['metric01'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            
            
            Nx_min_metric = df.sort_values('Nx Average')
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            Ny_min_metric = df.sort_values('Ny Average')
            Ny_min_metric = Ny_min_metric.drop_duplicates(subset='Property ID')
            Nxy_min_metric = df.sort_values('Nxy Average')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
                     
            Nx_max_metric = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric = Nx_max_metric.drop_duplicates(subset='Property ID')
            Ny_max_metric = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric = Ny_max_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            
            
            # KDF
            df['VonMisesMetric_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5)/df['C_capt_compression']
            VM_metric_kdf = df.sort_values('VonMisesMetric_kdf',ascending= False)
            VM_metric_kdf = VM_metric_kdf.drop_duplicates(subset='Property ID')
            
            df['Sp1Major1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major_kdf'] = (df[['Sp1Major1_kdf','Sp1Major2_kdf']].max(axis=1)) /df['C_capt_compression']
            Sp1Major_kdf = df.sort_values('Sp1Major_kdf',ascending= False)
            Sp1Major_kdf = Sp1Major_kdf.drop_duplicates(subset='Property ID')
            
            
            df['Sp1Minor1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor_kdf'] =( df[['Sp1Minor1_kdf','Sp1Minor2_kdf']].min(axis=1)) /df['C_capt_compression']
            
            Sp1Minor_kdf = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor_kdf = Sp1Minor_kdf.drop_duplicates(subset='Property ID')
            
            df['metric01_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5) /df['C_capt_compression']
            metric01_kdf = df.sort_values('metric01_kdf', ascending= False)
            metric01_kdf = metric01_kdf.drop_duplicates(subset='Property ID')
            df['metric02_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()) /df['C_capt_compression']
            metric02_kdf = df.sort_values('metric02_kdf', ascending= False)
            metric02_kdf = metric02_kdf.drop_duplicates(subset='Property ID')
            df['metric03_kdf'] =( (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric03_kdf = df.sort_values('metric03_kdf', ascending= False)
            metric03_kdf = metric03_kdf.drop_duplicates(subset='Property ID')
            df['metric04_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric04_kdf = df.sort_values('metric04_kdf', ascending= False)
            metric04_kdf = metric04_kdf.drop_duplicates(subset='Property ID')
            df['metric05_kdf'] = ((2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric05_kdf = df.sort_values('metric05_kdf', ascending= False)
            metric05_kdf = metric05_kdf.drop_duplicates(subset='Property ID')
            df['metric06_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric06_kdf = df.sort_values('metric06_kdf', ascending= False)
            metric06_kdf = metric06_kdf.drop_duplicates(subset='Property ID')
            
            
            Nx_min_metric_kdf = df.sort_values('Nx Average')
            Nx_min_metric_kdf = Nx_min_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_min_metric_kdf = df.sort_values('Ny Average')
            Ny_min_metric_kdf = Ny_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_min_metric_kdf = df.sort_values('Nxy Average')
            Nxy_min_metric_kdf = Nxy_min_metric_kdf.drop_duplicates(subset='Property ID')
                     
            Nx_max_metric_kdf = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric_kdf = Nx_max_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_max_metric_kdf = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric_kdf = Ny_max_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_max_metric_kdf = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric_kdf = Nxy_max_metric_kdf.drop_duplicates(subset='Property ID')           
            
            
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                Nx_min_metric,
                Ny_min_metric,
                Nxy_min_metric,
                Nx_max_metric,
                Ny_max_metric,
                Nxy_max_metric,
                VM_metric_kdf,
                Sp1Major_kdf,
                Sp1Minor_kdf,
                Nxy_min_metric_kdf,
                Nxy_max_metric_kdf,
                metric01_kdf,
                metric02_kdf,
                metric03_kdf,
                metric04_kdf,
                metric05_kdf,
                metric06_kdf,
                Nx_min_metric_kdf,
                Ny_min_metric_kdf,
                Nxy_min_metric_kdf,
                Nx_max_metric_kdf,
                Ny_max_metric_kdf,
                Nxy_max_metric_kdf]
            df = pd.concat(pd_list, axis=0)
            
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            
            return df
        elif failure_type=='TRES':
            df = c_env_bv(df,'CAI')
            df['C_capt_compression'] = df['c_env']*df['c_b']
                 
            df['VonMisesMetric'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5
            VM_metric = df.sort_values('VonMisesMetric',ascending= False)
            VM_metric = VM_metric.drop_duplicates(subset='Property ID')
            
            df['Sp1Major1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major'] = df[['Sp1Major1','Sp1Major2']].max(axis=1)
            Sp1Major = df.sort_values('Sp1Major',ascending= False)
            Sp1Major = Sp1Major.drop_duplicates(subset='Property ID')
            
            
            df['Sp1Minor1'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor'] = df[['Sp1Minor1','Sp1Minor2']].min(axis=1)
            
            Sp1Minor = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor = Sp1Minor.drop_duplicates(subset='Property ID')
            
            df['metric01'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5
            metric01 = df.sort_values('metric01', ascending= False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            df['metric02'] = (df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()
            metric02 = df.sort_values('metric02', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            df['metric03'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 
            metric03 = df.sort_values('metric03', ascending= False)
            metric03 = metric03.drop_duplicates(subset='Property ID')
            df['metric04'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 
            metric04 = df.sort_values('metric04', ascending= False)
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            
            
            Nx_min_metric = df.sort_values('Nx Average')
            Nx_min_metric = Nx_min_metric.drop_duplicates(subset='Property ID')
            Ny_min_metric = df.sort_values('Ny Average')
            Ny_min_metric = Ny_min_metric.drop_duplicates(subset='Property ID')
            Nxy_min_metric = df.sort_values('Nxy Average')
            Nxy_min_metric = Nxy_min_metric.drop_duplicates(subset='Property ID')
                     
            Nx_max_metric = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric = Nx_max_metric.drop_duplicates(subset='Property ID')
            Ny_max_metric = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric = Ny_max_metric.drop_duplicates(subset='Property ID')
            Nxy_max_metric = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric = Nxy_max_metric.drop_duplicates(subset='Property ID')
            
            
            Mx_min_metric = df.sort_values('Mx Average')
            Mx_min_metric = Mx_min_metric.drop_duplicates(subset='Property ID')
            Mx_max_metric = df.sort_values('Mx Average', ascending= False)
            Mx_max_metric = Mx_max_metric.drop_duplicates(subset='Property ID')
            
            My_min_metric = df.sort_values('My Average')
            My_min_metric = My_min_metric.drop_duplicates(subset='Property ID')
            My_max_metric = df.sort_values('My Average', ascending= False)
            My_max_metric = My_max_metric.drop_duplicates(subset='Property ID')
            
            Mxy_min_metric = df.sort_values('Mxy Average')
            Mxy_min_metric = Mxy_min_metric.drop_duplicates(subset='Property ID')
            Mxy_max_metric = df.sort_values('Mxy Average', ascending= False)
            Mxy_max_metric = Mxy_max_metric.drop_duplicates(subset='Property ID')
            
            # KDF
            df['VonMisesMetric_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2 - df['Nx Average'] * df['Ny Average'] + 3 * df['Nxy Average'] ** 2) ** 0.5)/df['C_capt_compression']
            VM_metric_kdf = df.sort_values('VonMisesMetric_kdf',ascending= False)
            VM_metric_kdf = VM_metric_kdf.drop_duplicates(subset='Property ID')
            
            df['Sp1Major1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Major_kdf'] = (df[['Sp1Major1_kdf','Sp1Major2_kdf']].max(axis=1)) /df['C_capt_compression']
            Sp1Major_kdf = df.sort_values('Sp1Major_kdf',ascending= False)
            Sp1Major_kdf = Sp1Major_kdf.drop_duplicates(subset='Property ID')
            
            
            df['Sp1Minor1_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 + (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor2_kdf'] = (df['Nx Average'] + df['Ny Average']) / 2 - (((df['Nx Average'] - df['Ny Average']) / 2) ** 2 + df['Nxy Average'] ** 2) ** 0.5
            df['Sp1Minor_kdf'] =( df[['Sp1Minor1_kdf','Sp1Minor2_kdf']].min(axis=1)) /df['C_capt_compression']
            
            Sp1Minor_kdf = df.sort_values('Sp1Minor',ascending= False)
            Sp1Minor_kdf = Sp1Minor_kdf.drop_duplicates(subset='Property ID')
            
            df['metric01_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5) /df['C_capt_compression']
            metric01_kdf = df.sort_values('metric01_kdf', ascending= False)
            metric01_kdf = metric01_kdf.drop_duplicates(subset='Property ID')
            df['metric02_kdf'] = ((df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + df['Nxy Average'].abs()) /df['C_capt_compression']
            metric02_kdf = df.sort_values('metric02_kdf', ascending= False)
            metric02_kdf = metric02_kdf.drop_duplicates(subset='Property ID')
            df['metric03_kdf'] =( (2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric03_kdf = df.sort_values('metric03_kdf', ascending= False)
            metric03_kdf = metric03_kdf.drop_duplicates(subset='Property ID')
            df['metric04_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 ) /df['C_capt_compression']
            metric04_kdf = df.sort_values('metric04_kdf', ascending= False)
            metric04_kdf = metric04_kdf.drop_duplicates(subset='Property ID')
            df['metric05_kdf'] = ((2*df['Nx Average'] ** 2 + df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric05_kdf = df.sort_values('metric05_kdf', ascending= False)
            metric05_kdf = metric05_kdf.drop_duplicates(subset='Property ID')
            df['metric06_kdf'] = ((df['Nx Average'] ** 2 + 2*df['Ny Average'] ** 2) ** 0.5 + (2*df['Nxy Average']).abs()) /df['C_capt_compression']
            metric06_kdf = df.sort_values('metric06_kdf', ascending= False)
            metric06_kdf = metric06_kdf.drop_duplicates(subset='Property ID')
            
            
            Nx_min_metric_kdf = df.sort_values('Nx Average')
            Nx_min_metric_kdf = Nx_min_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_min_metric_kdf = df.sort_values('Ny Average')
            Ny_min_metric_kdf = Ny_min_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_min_metric_kdf = df.sort_values('Nxy Average')
            Nxy_min_metric_kdf = Nxy_min_metric_kdf.drop_duplicates(subset='Property ID')
                     
            Nx_max_metric_kdf = df.sort_values('Nx Average', ascending=False)
            Nx_max_metric_kdf = Nx_max_metric_kdf.drop_duplicates(subset='Property ID')
            Ny_max_metric_kdf = df.sort_values('Ny Average', ascending=False)
            Ny_max_metric_kdf = Ny_max_metric_kdf.drop_duplicates(subset='Property ID')
            Nxy_max_metric_kdf = df.sort_values('Nxy Average', ascending=False)
            Nxy_max_metric_kdf = Nxy_max_metric_kdf.drop_duplicates(subset='Property ID')           
            
            
            pd_list = [
                VM_metric,
                Sp1Major,
                Sp1Minor,
                Nxy_min_metric,
                Nxy_max_metric,
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                Nx_min_metric,
                Ny_min_metric,
                Nxy_min_metric,
                Nx_max_metric,
                Ny_max_metric,
                Nxy_max_metric,
                VM_metric_kdf,
                Sp1Major_kdf,
                Sp1Minor_kdf,
                Nxy_min_metric_kdf,
                Nxy_max_metric_kdf,
                metric01_kdf,
                metric02_kdf,
                metric03_kdf,
                metric04_kdf,
                metric05_kdf,
                metric06_kdf,
                Nx_min_metric_kdf,
                Ny_min_metric_kdf,
                Nxy_min_metric_kdf,
                Nx_max_metric_kdf,
                Ny_max_metric_kdf,
                Nxy_max_metric_kdf,
                Mx_min_metric,
                Mx_max_metric,
                My_min_metric,
                My_max_metric,
                Mxy_min_metric,
                Mxy_max_metric]
            df = pd.concat(pd_list, axis=0)
            
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        elif failure_type=='COH':
            metric01 = df.sort_values('Nx', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Ny', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Nx')
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Ny')
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = df['Nxy'].abs()
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            df['metric07'] = (df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + df['Nxy'].abs()
            metric07 = df.sort_values('metric07', ascending= False)
            metric07 = metric07.drop_duplicates(subset='Property ID')
            df['metric08'] = (2 * df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5
            metric08 = df.sort_values('metric08', ascending= False)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            df['metric09'] = (df['Nx'] ** 2 + 2 * df['Ny'] ** 2) ** 0.5
            metric09 = df.sort_values('metric09', ascending= False)
            metric09 = metric09.drop_duplicates(subset='Property ID')
            df['metric10'] = (2 * df['Nx'] ** 2 + df['Ny'] ** 2) ** 0.5 + 2 * df['Nxy'].abs()
            metric10 = df.sort_values('metric10', ascending= False)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            df['metric11'] = (df['Nx'] ** 2 + 2 * df['Ny'] ** 2) ** 0.5 + 2 * df['Nxy'].abs()
            metric11 = df.sort_values('metric11', ascending= False)
            metric11 = metric11.drop_duplicates(subset='Property ID')
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10,
                metric11]
            df = pd.concat(pd_list,axis= 0)
            # df = df.drop_duplicates()
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            return df
        
        elif failure_type=='ILSS':
            
            metric01 = df.sort_values('Tx', ascending=False)
            metric01 = metric01.drop_duplicates(subset='Property ID')
            metric02 = df.sort_values('Ty', ascending= False)
            metric02 = metric02.drop_duplicates(subset='Property ID')
            metric03 = df.sort_values('Tx')
            metric03 = metric03.drop_duplicates(subset='Property ID')
            metric04 = df.sort_values('Ty')
            metric04 = metric04.drop_duplicates(subset='Property ID')
            df['metric05'] = (df['Tx'] ** 2 + df['Ty'] ** 2) ** 0.5
            metric05 = df.sort_values('metric05', ascending= False)
            metric05 = metric05.drop_duplicates(subset='Property ID')
            df['metric06'] = (df['Tx'] - df['Ty'] ) 
            metric06 = df.sort_values('metric06', ascending= False)
            metric06 = metric06.drop_duplicates(subset='Property ID')
            df['metric07'] = (df['Tx'] - df['Ty'] ) 
            metric07 = df.sort_values('metric07')
            metric07 = metric07.drop_duplicates(subset='Property ID')
            
            df_c = c_env_bv(df,'BOLT-PULL-THROUGH')
            df['metric08'] = df['Tx']/(df['c_env']*df['c_b'])
            metric08 = df.sort_values('metric08',ascending= False)
            metric08 = metric08.drop_duplicates(subset='Property ID')
            
            df['metric09'] = df['Tx']/(df['c_env']*df['c_b'])
            metric09 = df.sort_values('metric09')
            metric09 = metric09.drop_duplicates(subset='Property ID')
            
            df['metric10'] = df['Ty']/(df['c_env']*df['c_b'])
            metric10 = df.sort_values('metric10',ascending= False)
            metric10 = metric10.drop_duplicates(subset='Property ID')
            
            df['metric11'] = df['Ty']/(df['c_env']*df['c_b'])
            metric11 = df.sort_values('metric11')
            metric11 = metric11.drop_duplicates(subset='Property ID')
            
            df['metric12'] = (df['Tx'] ** 2 + df['Ty'] ** 2) ** 0.5/(df['c_env']*df['c_b'])
            metric12 = df.sort_values('metric05', ascending= False)
            metric12 = metric12.drop_duplicates(subset='Property ID')
            df['metric13'] = (df['Tx'] - df['Ty'] ) /(df['c_env']*df['c_b'])
            metric13 = df.sort_values('metric13', ascending= False)
            metric13 = metric13.drop_duplicates(subset='Property ID')
            df['metric14'] = (df['Tx'] - df['Ty'] ) /(df['c_env']*df['c_b'])
            metric14 = df.sort_values('metric14')
            metric14 = metric14.drop_duplicates(subset='Property ID')
            
            
            pd_list = [
                metric01,
                metric02,
                metric03,
                metric04,
                metric05,
                metric06,
                metric07,
                metric08,
                metric09,
                metric10,
                metric11,
                metric12,
                metric13,
                metric14]
            df = pd.concat(pd_list,axis= 0)
            df = df.drop_duplicates(subset=['Property ID','Subcase ID'])
            
            del df['c_env']
            del df['c_b']
            df = df[[
                'Element ID',
                'Property ID',
                'Subcase ID',
                'Tx',
                'Ty',
                'Temperature',
                'Environment',
                'n1',
                'n2',
                'n3',
                'n4',
                'Material'
                ]]
            return df
        

            
    elif loadcase_reduction_flag==0:
        return df



    
#%% Stress Toolbox Bridge        
def stress_toolbox_bridge(stress_toolbox_path,output_dir,df_input,failure_type,wb,analysis_type,joint_flag=None):
    if failure_type == 'StrCon':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)
        peak_stress = []
        kt_value = []
        df_input = df_input.reset_index(drop=True)
        print('Stress Concentration is solving')
        for data in df_input.index:
            print("StrCon " + str(np.round(data/len(df_input)*100,0))+"/100")
            wb.sheets['Open Hole Stress Calculation'].range('C27').value = df_input['Length'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C28').value = df_input['Width'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C31').value = df_input['Sx'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C32').value = df_input['Sy'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C33').value = df_input['Sxy'].iloc[data]
            # wb.sheets['Open Hole Stress Calculation'].range('C20').value = df_input['Hole Geometry'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C20').value = df_input['Hole Geometry'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C22').value = df_input['Dhole'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C23').value = df_input['Dhole 2'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].range('C24').value = df_input['Hc / angle'].iloc[data]
            wb.sheets['Open Hole Stress Calculation'].api.Calculate()
            value_stress = wb.sheets['Open Hole Stress Calculation'].range('AE10').value
            value_kt = wb.sheets['Open Hole Stress Calculation'].range('AE11').value
            peak_stress.append(value_stress)
            kt_value.append(value_kt)
            # df_output = df_output.append({'Kt':wb.sheets['Open Hole Stress Calculation'].range('AE11').value,'Peak Stress':wb.sheets['Open Hole Stress Calculation'].range('AE10').value},ignore_index=True)
            
        # wb.save()
        print('Stress Concentration is solved')
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        
        if len(df_input.values.shape) == 1:
            df_kt = pd.DataFrame({'Kt':df_output_mat[0]},index=[0])
            df_peak_stress = pd.DataFrame({'Peak Stress':df_output_mat[1]},index=[0])
        
        else:
            df_kt = pd.DataFrame(kt_value,columns= ['Kt'])
            df_peak_stress = pd.DataFrame(peak_stress,columns=['Peak Stress'])
        df_input = pd.concat([df_input, df_kt, df_peak_stress], axis=1)
        
        # df_input['Required_Thickness'] = df_input['Panel Average Thickness'] * df_input['Peak Stress'] / df_input['Allowable'] + 0.05
        df_input = df_input[df_input['Property ID'].notna()]
        df_input['RF'] = df_input['Allowable'] / abs(df_input['Peak Stress'])
        # df_input['Required_Thickness'] = df_input['Required_Thickness'].round(1)
        # df_input['Required_Thickness'] = np.where(df_input['Required_Thickness'] < 1.2, 1.2, df_input['Required_Thickness'])
        df_input = df_input[[
            'Element ID',
            'Subcase ID',
            'Property ID',
            'Sx',
            'Sy',
            'Sxy',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            't',
            'Length',
            'Width',
            'Hole Geometry',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Kt',
            'Peak Stress',
            'Material',
            'Allowable',
            'Temperature',
            'RF']]
        if analysis_type == 'final analysis':
            output2 = output_dir + '/Stress_Concentration_Summary.csv'
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Element ID',
                'Subcase ID',
                'Property ID',
                'Sx',
                'Sy',
                'Sxy',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'Tx',
                'Ty',
                't',
                'Length',
                'Width',
                'Hole Geometry',
                'Dhole',
                'Dhole 2',
                'Hc / angle',
                'Kt',
                'Peak Stress',
                'Material',
                'Allowable',
                'Temperature',
                'RF'], index=False)
        elif analysis_type == 'detailed sizing':
            output2 = output_dir + '/Stress_Concentration_Final_RF_Check.csv'
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Element ID',
                'Subcase ID',
                'Property ID',
                'Sx',
                'Sy',
                'Sxy',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'Tx',
                'Ty',
                't',
                'Length',
                'Width',
                'Hole Geometry',
                'Dhole',
                'Dhole 2',
                'Hc / angle',
                'Kt',
                'Peak Stress',
                'Material',
                'Allowable',
                'Temperature',
                'RF'], index=False)
        return df_input
    elif failure_type=='IrB2D':
        # app = xw.App(visible=False)
        # print(df_input.columns)
        # if analysis_type == 'rapid sizing':    
        #     df_input['comparative_load'] =((df_input['n1']+df_input['n2']+df_input['n3']+df_input['n4'])/10)*df_input['comparative_load']
        if analysis_type == 'final analysis':
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:17]
        elif analysis_type in ["rapid sizing" , "detailed sizing"]:
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:17]
            
        print('Interrivet buckling 2D is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == 'final analysis':    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    df_input_mat_copying=df_input_mat[cnt_rows:len(df_input_mat)]
                    df_input_mat_copying[:,2:6]=df_input_mat_copying[:,2:6].astype(int)
                    wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat_copying
                    wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interrivet Buckling-Automation'].range('P9','T'+str(len(df_input_mat)+8-cnt_rows)).value
                else:
                    df_input_mat_copying=df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    df_input_mat_copying[:,2:6]=df_input_mat_copying[:,2:6].astype(int)
                    wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat_copying
                    wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interrivet Buckling-Automation'].range('P9','T5008').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('IrB2D '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
        elif analysis_type in ["rapid sizing" , "detailed sizing"]:
            df_input_mat[:,2:6]=df_input_mat[:,2:6].astype(int)
            wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat
            wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
            df_output_mat = wb.sheets['Interrivet Buckling-Automation'].range('P9','T'+str(len(df_input_mat)+8)).value
            
        df_output_mat = np.array(df_output_mat)
        print('Interrivet buckling 2D is solved')
        df_input = df_input.reset_index(drop=True)
        
        if analysis_type in ["rapid sizing" , "detailed sizing"]:
            del df_input['RF']
            del df_input['Cir, buckling coefficient']
            del df_input['Inter Rivet Buckling Allowable (MPa)']
            del df_input['B-Value Knock-Down Factor']
            del df_input['Plate Thickness']
        
        if len(df_output_mat.shape) == 1:
            df_RF = pd.DataFrame({'RF':df_output_mat[0]},index=[0])
            df_Cir = pd.DataFrame({'Cir, buckling coefficient':df_output_mat[1]},index=[0])
            df_IrBALL = pd.DataFrame({'Inter Rivet Buckling Allowable (MPa)':df_output_mat[2]},index=[0])
            df_BvKDF = pd.DataFrame({'B-Value Knock-Down Factor':df_output_mat[3]},index=[0])
            df_t = pd.DataFrame({'Plate Thickness':df_output_mat[4]},index=[0])     
            df_input = pd.concat([df_input,df_RF, df_Cir, df_IrBALL,df_BvKDF,df_t], axis=1) 
        else:
            df_RF = pd.DataFrame(df_output_mat[:,0],columns= ['RF'])
            df_Cir = pd.DataFrame(df_output_mat[:,1],columns=['Cir, buckling coefficient'])
            df_IrBALL = pd.DataFrame(df_output_mat[:,2],columns=['Inter Rivet Buckling Allowable (MPa)'])
            df_BvKDF = pd.DataFrame(df_output_mat[:,3],columns=['B-Value Knock-Down Factor'])
            df_t = pd.DataFrame(df_output_mat[:,4],columns=['Plate Thickness'])      
            df_input = pd.concat([df_input,df_RF, df_Cir, df_IrBALL,df_BvKDF,df_t], axis=1)
         
        if analysis_type == 'final analysis':    
            # df_input['Applied Load [MPa]'] = df_input['comparative_load'] / ((df_input['n1']+df_input['n2']+df_input['n3']+df_input['n4'])/10)
            
            
            # print(df_input.columns)    
            output2 = output_dir + '/Interrivet_Buckling_2D_Summary.csv'
            # df_input['RF']=(df_input['RF'].astype(float)**2)**0.5
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Applied Load [N/mm]',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
            df_input.to_csv(output2, encoding='utf-8', index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Interrivet_Buckling_2D_Final_RF_Check.csv'
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Applied Load [N/mm]',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
            df_input.to_csv(output2, encoding='utf-8',index=False)
            
            
        return df_input
    elif failure_type=='IrB1D':
        # app = xw.App(visible=False)
  
        if analysis_type == "final analysis":
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,5:19]
        elif analysis_type in ["rapid sizing" , "detailed sizing"]:
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:17]
            
        print('Interrivet buckling 1D is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == "final analysis":    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interrivet Buckling-Automation'].range('P9','T'+str(len(df_input_mat)+8-cnt_rows)).value
                else:
                    wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interrivet Buckling-Automation'].range('P9','T5008').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('IrB1D '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
                    
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:
            df_output_mat = list()
            wb.sheets['Interrivet Buckling-Automation'].range('B9').value = df_input_mat
            wb.sheets['Interrivet Buckling-Automation'].api.Calculate()
            df_output_mat = df_output_mat + wb.sheets['Interrivet Buckling-Automation'].range('P9','T'+str(len(df_input_mat)+8)).value
            
            
            
        df_output_mat = np.array(df_output_mat)
        print('Interrivet buckling 1D is solved')
        df_input = df_input.reset_index(drop=True)
        
        
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:
            del df_input['RF']
            del df_input['Cir, buckling coefficient']
            del df_input['Inter Rivet Buckling Allowable (MPa)']
            del df_input['B-Value Knock-Down Factor']
            del df_input['Plate Thickness']


        print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        if len(df_output_mat.shape) == 1:
            df_RF = pd.DataFrame({'RF':df_output_mat[0]},index=[0])
            df_Cir = pd.DataFrame({'Cir, buckling coefficient':df_output_mat[1]},index=[0])
            df_IrBALL = pd.DataFrame({'Inter Rivet Buckling Allowable (MPa)':df_output_mat[2]},index=[0])
            df_BvKDF = pd.DataFrame({'B-Value Knock-Down Factor':df_output_mat[3]},index=[0])
            df_t = pd.DataFrame({'Plate Thickness':df_output_mat[4]},index=[0])     
            df_input = pd.concat([df_input,df_RF, df_Cir, df_IrBALL,df_BvKDF,df_t], axis=1) 
        else:
            
            df_RF = pd.DataFrame(df_output_mat[:,0],columns= ['RF'])
            df_Cir = pd.DataFrame(df_output_mat[:,1],columns=['Cir, buckling coefficient'])
            df_IrBALL = pd.DataFrame(df_output_mat[:,2],columns=['Inter Rivet Buckling Allowable (MPa)'])
            df_BvKDF = pd.DataFrame(df_output_mat[:,3],columns=['B-Value Knock-Down Factor'])
            df_t = pd.DataFrame(df_output_mat[:,4],columns=['Plate Thickness'])      
            df_input = pd.concat([df_input,df_RF, df_Cir, df_IrBALL,df_BvKDF,df_t], axis=1) 
        
        if analysis_type == "final analysis":
            output2 = output_dir + '/Interrivet_Buckling_1D_Summary.csv'
            # df_input['RF']=(df_input['RF'].astype(float)**2)**0.5
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Nx',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Nx',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness'], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Interrivet_Buckling_1D_Final_RF_Check.csv'
            # df_input['RF']=(df_input['RF'].astype(float)**2)**0.5
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Nx',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
            df_input.to_csv(output2, encoding='utf-8',index=False)
        return df_input
    elif failure_type=='BuckOns':
        # app = xw.App(visible=False)
        stress_toolbox_dir_ind = stress_toolbox_path.rindex('TF-X')
        stress_toolbox_dir = stress_toolbox_path[0:stress_toolbox_dir_ind]
        # wb = xw.Book(stress_toolbox_path)
        if analysis_type == "final analysis":
            print('Buckling is solving')
            df_input_i = pd.DataFrame(columns=['Load Case Name'])
            df_input_i['Load Case Name'] = df_input['Subcase ID'].copy()
            df_input = pd.concat([df_input,df_input_i],axis=1)
        # df_input.rename(columns={'Load Case Name':'Subcase ID'}, inplace=True)
        if analysis_type in ["rapid sizing" , "detailed sizing"]:
            del df_input['RF']
            del df_input['NxU Critical (N/mm)']
            del df_input['NyU Critical (N/mm)']
            del df_input['Nxy Critical (N/mm)']
            del df_input['Hole Reduction Factor']
        
        df_input_rearranged = df_input[[
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',  
            'Load Case Name',
            'NxU',
            'NxL',
            'NyU',
            'NyL',
            'Nxy',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff']]
        
        
        df_input_mat = df_input_rearranged.values
        wb.sheets['Panel Buckling Ritz-Autom'].range('B12','AX5099').clear_contents()
        wb.sheets['Panel Buckling Ritz-Autom'].range('AY12','DW5099').clear_contents()
        # print(str(df_input_mat.shape[0]))
        if (df_input_mat.shape[0]+8) > 9:
            wb.sheets['Panel Buckling Ritz-Autom'].range('AY11','DW11').copy(wb.sheets['Panel Buckling Ritz-Autom'].range('AY12','DW'+str(df_input_mat.shape[0]+10)))
            
        wb.sheets['Panel Buckling Ritz-Autom'].range('M2').value = stress_toolbox_dir
        wb.sheets['Panel Buckling Ritz-Autom'].range('B11').value = df_input_mat[:,:]
        # wb.sheets['Panel Buckling Ritz-Autom'].range('Q9').value = df_input_mat[:,15:].astype(int)
        wb.sheets['Panel Buckling Ritz-Autom'].api.Calculate()    
        wb.save()
        
        os1.system('cd /d "' + ritz_batch_exe_dir+ "\\" + '"\n')
        os1.system('Ritz_batch "' + stress_toolbox_path+'" "8" "Batch" "0" "0" "0" "0" "0" "0" "0" "0" "0" "8" "0" "0" "0" "0" "0"' + '\n')
        
        
        #copy result csv to given result dir
        
        df_reread = pd.read_csv(ritz_batch_exe_dir+'\\Ritz_Buckling_Autom.csv', sep=',')
        if analysis_type == "final analysis":
            output2 = output_dir + '\\Buckling_Onset.csv'
            print('Buckling is solved')
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '\\Buckling_Onset_Final_RF_Check.csv'
        elif analysis_type == "rapid sizing": 
            output2 = output_dir + '\\Buckling_Onset_sized.csv'
        df_reread = df_reread[['RF','NxU Critical (N/mm)','NyU Critical (N/mm)','Nxy Critical (N/mm)','Hole Reduction Factor']]
        # print(df_input)
        df_input = df_input.reset_index(drop=True)
        df_input = pd.concat([df_input,df_reread], axis=1)
        df_input = df_input[[
            'Subcase ID',
            'Property ID',
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',  
            'Load Case Name',
            'NxU',
            'NxL',
            'NyU',
            'NyL',
            'Nxy',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff',
            'RF',
            'NxU Critical (N/mm)',
            'NyU Critical (N/mm)',
            'Nxy Critical (N/mm)',
            'Hole Reduction Factor']]
        df_input.to_csv(output2, encoding='utf-8', index=False)
        # app.quit()
        
        
        return df_input     
    elif failure_type=='Crpl':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)
        if analysis_type == "final analysis":  
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:]
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:19]
            
        print('Crippling is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == "final analysis":    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Metallic Crippling-Automation'].range('B9').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Metallic Crippling-Automation'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Metallic Crippling-Automation'].range('R9','Z'+str(len(df_input_mat)+8-cnt_rows)).value
                    while "Unknown Error in function RF_Metallic_Crippling" in df_output_mat_debug:
                        wb.sheets['Metallic Crippling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Metallic Crippling-Automation'].range('R9','Z'+str(len(df_input_mat)+8-cnt_rows)).value    
                        
                else:
                    wb.sheets['Metallic Crippling-Automation'].range('B9').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Metallic Crippling-Automation'].api.Calculate()
                    df_output_mat_debug = np.array(wb.sheets['Metallic Crippling-Automation'].range('R9','Z5008').value)
                    error_iter_count = 0
                    while "Unknown Error in function RF_Metallic_Crippling" in df_output_mat_debug:
                        error_iter_count = error_iter_count + 1
                        wb.sheets['Metallic Crippling-Automation'].api.Calculate()
                        if error_iter_count == 10:
                            print('Unknown Error in function RF_Metallic_Crippling')
                    df_output_mat = df_output_mat + wb.sheets['Metallic Crippling-Automation'].range('R9','Z5008').value    
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('Crpl '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
                
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:
            df_output_mat = list()
            wb.sheets['Metallic Crippling-Automation'].range('B9').value = df_input_mat
            wb.sheets['Metallic Crippling-Automation'].api.Calculate()
            df_output_mat = df_output_mat + wb.sheets['Metallic Crippling-Automation'].range('R9','Z'+str(len(df_input_mat)+8)).value
            
            
            
        df_output_mat = np.array(df_output_mat)
        print('Crippling is solved')
        
        

        # wb.save()
        # wb.close()
        # app.quit()
        # print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:
            del df_input['RF']
            del df_input['Remarks']
            del df_input['Applied Stress']
            del df_input['Fcc']
            del df_input['Fcc1']
            del df_input['Fcc2']
            del df_input['Fcc3']
            del df_input['Fcc4']
            del df_input['Fcy']
        
        
        if len(df_output_mat.shape) == 1:
            df_RF = pd.DataFrame({'RF':df_output_mat[0]},index=[0])
            df_Remarks = pd.DataFrame({'Remarks':df_output_mat[1]},index=[0])
            df_AppliedStress = pd.DataFrame({'Applied Stress':df_output_mat[2]},index=[0])
            df_Fcc = pd.DataFrame({'Fcc':df_output_mat[3]},index=[0])
            df_Fcc1 = pd.DataFrame({'Fcc1':df_output_mat[4]},index=[0])     
            df_Fcc2 = pd.DataFrame({'Fcc2':df_output_mat[5]},index=[0])     
            df_Fcc3 = pd.DataFrame({'Fcc3':df_output_mat[6]},index=[0])     
            df_Fcc4 = pd.DataFrame({'Fcc4':df_output_mat[7]},index=[0])     
            df_Fcy = pd.DataFrame({'Fcy':df_output_mat[8]},index=[0])      
            df_input = pd.concat([df_input,df_RF,df_Remarks, df_AppliedStress, df_Fcc,df_Fcc1,df_Fcc2,df_Fcc3,df_Fcc4,df_Fcy], axis=1) 
        else:
            
            df_RF = pd.DataFrame(df_output_mat[:,0],columns= ['RF'])
            df_Remarks = pd.DataFrame(df_output_mat[:,1],columns=['Remarks'])
            df_AppliedStress = pd.DataFrame(df_output_mat[:,2],columns=['Applied Stress'])
            df_Fcc = pd.DataFrame(df_output_mat[:,3],columns=['Fcc'])
            df_Fcc1 = pd.DataFrame(df_output_mat[:,4],columns=['Fcc1'])
            df_Fcc2 = pd.DataFrame(df_output_mat[:,5],columns=['Fcc2'])
            df_Fcc3 = pd.DataFrame(df_output_mat[:,6],columns=['Fcc3'])
            df_Fcc4 = pd.DataFrame(df_output_mat[:,7],columns=['Fcc4'])
            df_Fcy = pd.DataFrame(df_output_mat[:,8],columns=['Fcy'])
            df_input = pd.concat([df_input,df_RF, df_Remarks, df_AppliedStress,df_Fcc,df_Fcc1,df_Fcc2,df_Fcc3,df_Fcc4,df_Fcy], axis=1)
        
        
        
        
        
        if analysis_type == "final analysis":
            output2 = output_dir + '/Metallic_Crippling_Summary.csv'
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'Section',
                'Type',
                'b1 (mm)',
                'b2 (mm)',
                'b3 (mm)',
                'b4 (mm)',
                'b5 (mm)',
                't1 (mm)',
                't2 (mm)',
                't3 (mm)',
                't4 (mm)',
                't5 (mm)',
                'R (mm)',
                'Allowable basis',
                'Axial Force',
                'RF',
                'Remarks',
                'Applied Stress',
                'Fcc',
                'Fcc1',
                'Fcc2',
                'Fcc3',
                'Fcc4',
                'Fcy']]
        
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'Section',
                'Type',
                'b1 (mm)',
                'b2 (mm)',
                'b3 (mm)',
                'b4 (mm)',
                'b5 (mm)',
                't1 (mm)',
                't2 (mm)',
                't3 (mm)',
                't4 (mm)',
                't5 (mm)',
                'R (mm)',
                'Allowable basis',
                'Axial Force',
                'RF',
                'Remarks',
                'Applied Stress',
                'Fcc',
                'Fcc1',
                'Fcc2',
                'Fcc3',
                'Fcc4',
                'Fcy'], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Metallic_Crippling_Final_RF_Check.csv'
            # df_input['RF']=(df_input['RF'].astype(float)**2)**0.5
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'Section',
                'Type',
                'b1 (mm)',
                'b2 (mm)',
                'b3 (mm)',
                'b4 (mm)',
                'b5 (mm)',
                't1 (mm)',
                't2 (mm)',
                't3 (mm)',
                't4 (mm)',
                't5 (mm)',
                'R (mm)',
                'Allowable basis',
                'Axial Force',
                'RF',
                'Remarks',
                'Applied Stress',
                'Fcc',
                'Fcc1',
                'Fcc2',
                'Fcc3',
                'Fcc4',
                'Fcy']]
            df_input.to_csv(output2, encoding='utf-8',index=False)
            # app.quit()
        return df_input
    elif failure_type=='LocBuck':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)   
        if "n1.1" not in df_input.columns:
            df_input['n1.1'] = 4
            df_input['n1.2'] = 4
            df_input['n1.3'] = 4
            df_input['n1.4'] = 4
            df_input = df_input[['Subcase ID','Property ID','Unloaded edges','Loaded Edge','a(mm)','b(mm)','Nx, flange (N/mm)','Nx, web (N/mm)','Transverse Shear Effect','Stiffener Type','Web Height','Material','Material 2','n1','n2','n3','n4','n1.1','n1.2','n1.3','n1.4','Axial Load on Section','RF','Nx,critical (One edge free one edge SS)','Nx,critical (Elastically Clamped)','Nx,critical (Simply Supported)','Cbv','Remarks','Nx,critical (Simply Supported) 2','σxcritical (One edge free one edge SS)','σxcritical (Elastically Clamped)','σxcritical (Simply Supported)']]
        if analysis_type == "final analysis":
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:]
        elif analysis_type in ["rapid sizing" , "detailed sizing"]:
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:22]
            
        print('Local Buckling is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        
        if analysis_type == "final analysis":
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Local Buckling-Automation'].range('B10').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Local Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Local Buckling-Automation'].range('V10','AG'+str(len(df_input_mat)+9-cnt_rows)).value
                else:
                    wb.sheets['Local Buckling-Automation'].range('B10').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Local Buckling-Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Local Buckling-Automation'].range('V10','AG5009').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('LocBuck '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
                
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:
            df_output_mat = list()
            wb.sheets['Local Buckling-Automation'].range('B10').value = df_input_mat
            wb.sheets['Local Buckling-Automation'].api.Calculate()
            df_output_mat = df_output_mat + wb.sheets['Local Buckling-Automation'].range('V10','AG'+str(len(df_input_mat)+9)).value
            
        df_output_mat = np.array(df_output_mat)
        print('Local Buckling is solved')
        # wb.save()
        # wb.close()
        # app.quit()
        # print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:
            del df_input['RF']
            del df_input['Nx,critical (One edge free one edge SS)']
            del df_input['Nx,critical (Elastically Clamped)']
            del df_input['Nx,critical (Simply Supported)']
            del df_input['Cbv']
            del df_input['Remarks']
            del df_input['Nx,critical (Simply Supported) 2']
            del df_input['σxcritical (One edge free one edge SS)']
            del df_input['σxcritical (Elastically Clamped)']
            del df_input['σxcritical (Simply Supported)']
        
        
        
        
        if len(df_output_mat.shape) == 1:
            df_RF = pd.DataFrame({'RF':df_output_mat[0]},index=[0])
            df_Nx_critical_free_ss = pd.DataFrame({'Nx,critical (One edge free one edge SS)':df_output_mat[1]},index=[0])
            df_Nx_critical_clamped = pd.DataFrame({'Nx,critical (Elastically Clamped)':df_output_mat[2]},index=[0])
            df_Nx_critical_ss = pd.DataFrame({'Nx,critical (Simply Supported)':df_output_mat[3]},index=[0])
            df_Cbv = pd.DataFrame({'Cbv':df_output_mat[4]},index=[0])     
            df_Remarks = pd.DataFrame({'Remarks':df_output_mat[5]},index=[0])     
            df_Nx_critical_ss_2 = pd.DataFrame({'Nx,critical (Simply Supported) 2':df_output_mat[6]},index=[0])     
            df_sigx_critical_free_ss = pd.DataFrame({'σxcritical (One edge free one edge SS)':df_output_mat[7]},index=[0])     
            df_sigx_critical_clamped = pd.DataFrame({'σxcritical (Elastically Clamped)':df_output_mat[8]},index=[0])        
            df_sigx_critical_ss = pd.DataFrame({'σxcritical (Simply Supported)':df_output_mat[9]},index=[0])      
            df_input = pd.concat([df_input,df_RF,df_Nx_critical_free_ss,df_Nx_critical_clamped,df_Nx_critical_ss,df_Cbv,df_Remarks,df_Nx_critical_ss_2,df_sigx_critical_free_ss,df_sigx_critical_clamped,df_sigx_critical_ss], axis=1)
        
        else:
            df_RF = pd.DataFrame(df_output_mat[:,0],columns= ['RF'])
            df_Nx_critical_free_ss = pd.DataFrame(df_output_mat[:,1],columns=['Nx,critical (One edge free one edge SS)'])
            df_Nx_critical_clamped = pd.DataFrame(df_output_mat[:,2],columns=['Nx,critical (Elastically Clamped)'])
            df_Nx_critical_ss = pd.DataFrame(df_output_mat[:,3],columns=['Nx,critical (Simply Supported)'])
            df_Cbv = pd.DataFrame(df_output_mat[:,4],columns=['Cbv'])
            df_Remarks = pd.DataFrame(df_output_mat[:,5],columns=['Remarks'])
            df_Nx_critical_ss_2 = pd.DataFrame(df_output_mat[:,6],columns=['Nx,critical (Simply Supported) 2'])
            df_sigx_critical_free_ss = pd.DataFrame(df_output_mat[:,7],columns=['σxcritical (One edge free one edge SS)'])
            df_sigx_critical_clamped = pd.DataFrame(df_output_mat[:,8],columns=['σxcritical (Elastically Clamped)'])
            df_sigx_critical_ss = pd.DataFrame(df_output_mat[:,9],columns=['σxcritical (Simply Supported)'])
            df_input = pd.concat([df_input,df_RF,df_Nx_critical_free_ss,df_Nx_critical_clamped,df_Nx_critical_ss,df_Cbv,df_Remarks,df_Nx_critical_ss_2,df_sigx_critical_free_ss,df_sigx_critical_clamped,df_sigx_critical_ss], axis=1)
        
        output2 = output_dir + '/Local_Buckling_Summary.csv'
        if analysis_type == "final analysis":
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Unloaded edges',
                'Loaded Edge',
                'a(mm)',
                'b(mm)',
                'Nx, flange (N/mm)',
                'Nx, web (N/mm)',
                'Transverse Shear Effect',
                'Stiffener Type',
                'Web Height',
                'Material',
                'Material 2',
                'n1',
                'n2',
                'n3',
                'n4',
                'Axial Load on Section',
                'RF',
                'Nx,critical (One edge free one edge SS)',
                'Nx,critical (Elastically Clamped)',
                'Nx,critical (Simply Supported)',
                'Cbv',
                'Remarks',
                'Nx,critical (Simply Supported) 2',
                'σxcritical (One edge free one edge SS)',
                'σxcritical (Elastically Clamped)',
                'σxcritical (Simply Supported)'
                ]]
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Subcase ID',
                'Property ID',
                'Unloaded edges',
                'Loaded Edge',
                'a(mm)',
                'b(mm)',
                'Nx, flange (N/mm)',
                'Nx, web (N/mm)',
                'Transverse Shear Effect',
                'Stiffener Type',
                'Web Height',
                'Material',
                'Material 2',
                'n1',
                'n2',
                'n3',
                'n4',
                'Axial Load on Section',
                'RF',
                'Nx,critical (One edge free one edge SS)',
                'Nx,critical (Elastically Clamped)',
                'Nx,critical (Simply Supported)',
                'Cbv',
                'Remarks',
                'Nx,critical (Simply Supported) 2',
                'σxcritical (One edge free one edge SS)',
                'σxcritical (Elastically Clamped)',
                'σxcritical (Simply Supported)'
                ], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Local_Buckling_Final_RF_Check.csv'
            # df_input['RF']=(df_input['RF'].astype(float)**2)**0.5
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Unloaded edges',
                'Loaded Edge',
                'a(mm)',
                'b(mm)',
                'Nx, flange (N/mm)',
                'Nx, web (N/mm)',
                'Transverse Shear Effect',
                'Stiffener Type',
                'Web Height',
                'Material',
                'Material 2',
                'n1',
                'n2',
                'n3',
                'n4',
                'Axial Load on Section',
                'RF',
                'Nx,critical (One edge free one edge SS)',
                'Nx,critical (Elastically Clamped)',
                'Nx,critical (Simply Supported)',
                'Cbv',
                'Remarks',
                'Nx,critical (Simply Supported) 2',
                'σxcritical (One edge free one edge SS)',
                'σxcritical (Elastically Clamped)',
                'σxcritical (Simply Supported)']]
            df_input.to_csv(output2, encoding='utf-8',index=False)
        return df_input     
    elif failure_type=='UNTCHD':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)
        if analysis_type == "final analysis":
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:]
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,3:21]
        
        
        print('Composite Unnotched Strength is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == "final analysis":    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Unnotched Strength - Automation'].range('B9').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Unnotched Strength - Automation'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Unnotched Strength - Automation'].range('T9','Y'+str(len(df_input_mat)+8-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['Unnotched Strength - Automation'].api.Calculate()
                        print("NaN")
                    df_output_mat = df_output_mat + wb.sheets['Unnotched Strength - Automation'].range('T9','Y'+str(len(df_input_mat)+8-cnt_rows)).value
                else:
                    wb.sheets['Unnotched Strength - Automation'].range('B9').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Unnotched Strength - Automation'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Unnotched Strength - Automation'].range('T9', 'Y5008').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['Unnotched Strength - Automation'].api.Calculate()
    
                    df_output_mat = df_output_mat + wb.sheets['Unnotched Strength - Automation'].range('T9', 'Y5008').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('UNTCHD '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            wb.sheets['Unnotched Strength - Automation'].range('B9').value = df_input_mat
            wb.sheets['Unnotched Strength - Automation'].api.Calculate()
            df_output_mat = wb.sheets['Unnotched Strength - Automation'].range('T9','Y'+str(len(df_input_mat)+8)).value
        df_output_mat = np.array(df_output_mat)
        print('Composite Unnotched Strength is solved')
        # wb.save()
        # wb.close()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            del df_input['RF']
            del df_input['Failure Type2']
            del df_input['Cen']
            del df_input['Cbv']
        
        df_RF = pd.DataFrame(df_output_mat[:,1],columns= ['RF'])
        df_Failure_Type = pd.DataFrame(df_output_mat[:,2],columns=['Failure Type'])
        df_Cen = pd.DataFrame(df_output_mat[:,3],columns=['Cen'])
        df_Cbv = pd.DataFrame(df_output_mat[:,4],columns=['Cbv'])
        
        
        df_input = pd.concat([df_input,df_RF,df_Failure_Type,df_Cen,df_Cbv], axis=1)
        if analysis_type == "final analysis":  
            output2 = output_dir + '/Composite_Unnotched_Strength_Summary.csv'
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'RF',
                'Failure Type',
                'Cen',
                'Cbv'
                ]]
            df_input.to_csv(output2, encoding='utf-8', header=[
                
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'RF',
                'Failure Type',
                'Cen',
                'Cbv'
                ], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Composite_Unnotched_Strength_Final_RF_Check.csv'
            df_input = df_input[[
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'RF',
                'Failure Type',
                'Cen',
                'Cbv'
                ]]
            df_input.to_csv(output2, encoding='utf-8',index=False)
        return df_input    
    
    elif failure_type=='ERES':
        if analysis_type == 'final analysis':
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:]
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:18]
            
        print('Composite Edge Residual Strength is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == 'final analysis':    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Edge Residual Str-Autom'].range('B9').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Edge Residual Str-Autom'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Edge Residual Str-Autom'].range('R9','AF'+str(len(df_input_mat)+8-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['Edge Residual Str-Autom'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Edge Residual Str-Autom'].range('R9','AF'+str(len(df_input_mat)+8-cnt_rows)).value
                else:
                    wb.sheets['Edge Residual Str-Autom'].range('B9').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Edge Residual Str-Autom'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Edge Residual Str-Autom'].range('R9', 'AF5008').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['Edge Residual Str-Autom'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Edge Residual Str-Autom'].range('R9', 'AF5008').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('ERES '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            wb.sheets['Edge Residual Str-Autom'].range('B9').value = df_input_mat
            wb.sheets['Edge Residual Str-Autom'].api.Calculate()
            df_output_mat = wb.sheets['Edge Residual Str-Autom'].range('R9','AF'+str(len(df_input_mat)+8)).value
            
        df_output_mat = np.array(df_output_mat)
        print('Composite Edge Residual Strength is solved')
        
        
        print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            del df_input['RF']
            del df_input['Critical Direction']
            del df_input['Compression Strain Allowable']
            del df_input['Tension Strain Allowable']
            del df_input['Cthickness']
            del df_input['Clayup']
            del df_input['Ccurvature']
            del df_input['Cdetectability']
            del df_input['Cen']
            del df_input['Cbv']
            del df_input['Applied Strain exx']
            del df_input['Applied Strain eyy']
            del df_input['Applied Strain gxy']
        
        df_RF = pd.DataFrame(df_output_mat[:,1],columns= ['RF'])
        df_Critical_Direction = pd.DataFrame(df_output_mat[:,2],columns= ['Critical Direction'])
        df_Compression_Strain_Allowable = pd.DataFrame(df_output_mat[:,3],columns=['Compression Strain Allowable'])
        df_Tension_Strain_Allowable = pd.DataFrame(df_output_mat[:,4],columns=['Tension Strain Allowable'])
        df_Cthickness = pd.DataFrame(df_output_mat[:,5],columns=['Cthickness'])
        df_Clayup = pd.DataFrame(df_output_mat[:,6],columns=['Clayup'])
        df_Ccurvature = pd.DataFrame(df_output_mat[:,7],columns=['Ccurvature'])
        df_Cdetectability = pd.DataFrame(df_output_mat[:,8],columns=['Cdetectability'])
        df_Cen = pd.DataFrame(df_output_mat[:,9],columns=['Cen'])
        df_Cbv = pd.DataFrame(df_output_mat[:,10],columns=['Cbv'])
        df_AppliedStrain_exx = pd.DataFrame(df_output_mat[:,12],columns=['Applied Strain exx'])
        df_AppliedStrain_eyy = pd.DataFrame(df_output_mat[:,13],columns=['Applied Strain eyy'])
        df_AppliedStrain_gxy = pd.DataFrame(df_output_mat[:,14],columns=['Applied Strain gxy'])
        
        
        df_input = pd.concat([df_input,df_Critical_Direction,df_RF,df_Compression_Strain_Allowable,df_Tension_Strain_Allowable,df_Cthickness,df_Clayup,df_Ccurvature,df_Cdetectability,df_Cen,df_Cbv,df_AppliedStrain_exx,df_AppliedStrain_eyy,df_AppliedStrain_gxy], axis=1)
        if analysis_type == 'final analysis':
            output2 = output_dir + '/Composite_Edge_Residual_Strength_Summary.csv'
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Curvature',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'RF',
                'Critical Direction',
                'Compression Strain Allowable',
                'Tension Strain Allowable',
                'Cthickness',
                'Clayup',
                'Ccurvature',
                'Cdetectability',
                'Cen',
                'Cbv',
                'Applied Strain exx',
                'Applied Strain eyy',
                'Applied Strain gxy'
                ]]
            df_input.to_csv(output2, encoding='utf-8', header=[
                
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Curvature',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'RF',
                'Critical Direction',
                'Compression Strain Allowable',
                'Tension Strain Allowable',
                'Cthickness',
                'Clayup',
                'Ccurvature',
                'Cdetectability',
                'Cen',
                'Cbv',
                'Applied Strain exx',
                'Applied Strain eyy',
                'Applied Strain gxy'
                ], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Composite_Edge_Residual_Strength_Final_RF_Check.csv'
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Curvature',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'RF',
                'Critical Direction',
                'Compression Strain Allowable',
                'Tension Strain Allowable',
                'Cthickness',
                'Clayup',
                'Ccurvature',
                'Cdetectability',
                'Cen',
                'Cbv',
                'Applied Strain exx',
                'Applied Strain eyy',
                'Applied Strain gxy'
                ]]
            df_input.to_csv(output2, encoding='utf-8',index=False)
        return df_input    
    
    elif failure_type=='TRES':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)
        # wb.activate()
        # app = xw.apps.active.api
        if analysis_type == 'final analysis':
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:]
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            df_input_mat = df_input.values
            df_input_mat = df_input_mat[:,2:27]
            
        print('Composite Transverse Residual Strength is solving')
        if len(df_input_mat) < 5000:
            repeat_copying = 1
        else:
            repeat_copying = np.ceil(len(df_input_mat)/5000)
        if analysis_type == 'final analysis':    
            cnt_rows = 0
            df_output_mat = list()
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['TR Residual Str. - Automation'].range('B9').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['TR Residual Str. - Automation'].api.Calculate()
                    df_output_mat_debug = wb.sheets['TR Residual Str. - Automation'].range('AA9','AT'+str(len(df_input_mat)+8-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['TR Residual Str. - Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['TR Residual Str. - Automation'].range('AA9','AT'+str(len(df_input_mat)+8-cnt_rows)).value
                else:
                    wb.sheets['TR Residual Str. - Automation'].range('B9').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['TR Residual Str. - Automation'].api.Calculate()
                    df_output_mat_debug = wb.sheets['TR Residual Str. - Automation'].range('AA9','AT5008').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                        wb.sheets['TR Residual Str. - Automation'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['TR Residual Str. - Automation'].range('AA9', 'AT5008').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('TRES '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
        elif analysis_type  in ["rapid sizing" , "detailed sizing"]:      
            wb.sheets['TR Residual Str. - Automation'].range('B9').value = df_input_mat
            wb.sheets['TR Residual Str. - Automation'].api.Calculate()
            df_output_mat = wb.sheets['TR Residual Str. - Automation'].range('AA9','AT'+str(len(df_input_mat)+8)).value
            
        df_output_mat = np.array(df_output_mat)
        print('Composite Transverse Residual Strength is solved')
        # app.close()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        if analysis_type  in ["rapid sizing" , "detailed sizing"]:  
            del df_input['RF']
            del df_input['Failure Direction']
            del df_input['Applied exx']
            del df_input['Applied eyy']
            del df_input['Applied gxy']
            
            
        df_RF = pd.DataFrame(df_output_mat[:,3],columns= ['RF'])
        df_Failure_Direction = pd.DataFrame(df_output_mat[:,4],columns=['Failure Direction'])
        df_Applied_exx = pd.DataFrame(df_output_mat[:,6],columns=['Applied exx'])
        df_Applied_eyy = pd.DataFrame(df_output_mat[:,7],columns=['Applied eyy'])
        df_Applied_gxy = pd.DataFrame(df_output_mat[:,8],columns=['Applied gxy'])

        df_input = pd.concat([df_input,df_RF,df_Failure_Direction,df_Applied_exx,df_Applied_eyy,df_Applied_gxy], axis=1)
        if analysis_type == 'final analysis':
            output2 = output_dir + '/Composite_Transverse_Residual_Strength_Summary.csv'
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Elastic Modulus',
                'Panel Width (mm)',
                'Stiffener Flange Width (mm)',
                'Impactor Diameter (mm)',
                'Impactor Material',
                'Impact Energy (J)',
                'Cut-off Dent Depth (mm)',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'RF',
                'Failure Direction',
                'Applied exx',
                'Applied eyy',
                'Applied gxy'
                ]]
            df_input.to_csv(output2, encoding='utf-8', header=[
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Elastic Modulus',
                'Panel Width (mm)',
                'Stiffener Flange Width (mm)',
                'Impactor Diameter (mm)',
                'Impactor Material',
                'Impact Energy (J)',
                'Cut-off Dent Depth (mm)',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'RF',
                'Failure Direction',
                'Applied exx',
                'Applied eyy',
                'Applied gxy'
                ], index=False)
        elif analysis_type == "detailed sizing":
            output2 = output_dir + '/Composite_Transverse_Residual_Strength_Final_RF_Check.csv'
            df_input = df_input[[
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Elastic Modulus',
                'Panel Width (mm)',
                'Stiffener Flange Width (mm)',
                'Impactor Diameter (mm)',
                'Impactor Material',
                'Impact Energy (J)',
                'Cut-off Dent Depth (mm)',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'RF',
                'Failure Direction',
                'Applied exx',
                'Applied eyy',
                'Applied gxy'
                ]]
            df_input.to_csv(output2, encoding='utf-8',index=False)
        return df_input   
    elif failure_type == 'COH':
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path)
        rfs1 = []
        modes1 = []
        df_input = df_input.reset_index(drop=True)
        print('Composite Open Hole is solving')
        for data in df_input.index:
            print("COH " + str(np.round(data/len(df_input)*100,0))+"/100")
            wb.sheets['Open Hole Strength'].range('C10').value = df_input['Material'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C12').value = df_input['n1'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C13').value = df_input['n2'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C14').value = df_input['n3'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C15').value = df_input['n4'].iloc[data]
            wb.sheets['Open Hole Strength'].range('D12').value = df_input['ply_angle1'].iloc[data]
            wb.sheets['Open Hole Strength'].range('D13').value = df_input['ply_angle2'].iloc[data]
            wb.sheets['Open Hole Strength'].range('D14').value = df_input['ply_angle3'].iloc[data]
            wb.sheets['Open Hole Strength'].range('D15').value = df_input['ply_angle4'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C16').value = df_input['aoff'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C17').value = df_input['Temperature'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C18').value = df_input['Environment'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C20').value = df_input['Hole Geometry'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C22').value = df_input['Dhole'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C23').value = df_input['Dhole 2'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C24').value = df_input['Hc / angle'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C27').value = df_input['Length'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C28').value = df_input['Width'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C31').value = df_input['Nx'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C32').value = df_input['Ny'].iloc[data]
            wb.sheets['Open Hole Strength'].range('C33').value = df_input['Nxy'].iloc[data]
            wb.sheets['Open Hole Strength'].api.Calculate()
            value_RF = wb.sheets['Open Hole Strength'].range('U22').value
            value_mode = wb.sheets['Open Hole Strength'].range('U23').value
            
            
            rfs1.append(value_RF)
            modes1.append(value_mode)
            # df_output = df_output.append({'Kt':wb.sheets['Open Hole Stress Calculation'].range('AE11').value,'Peak Stress':wb.sheets['Open Hole Stress Calculation'].range('AE10').value},ignore_index=True)
            
        # wb.save()
        print('Composite Open Hole is solved')
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        print('Stresstoolbox Quit')
        df_input = df_input.reset_index(drop=True)
        
        df_rf = pd.DataFrame(rfs1,columns= ['RF'])
        df_mode = pd.DataFrame(modes1,columns=['Failure Mode'])
        df_input = pd.concat([df_input, df_rf, df_mode], axis=1)
        
        output2 = output_dir + '/Composite_Open_Hole_Summary.csv'
        df_input = df_input[[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Length',
            'Width',
            'Hole Geometry',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Nx',
            'Ny',
            'Nxy',
            'Temperature',
            'RF',
            'Failure Mode']]
        df_input.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'Length',
            'Width',
            'Hole Geometry',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Nx',
            'Ny',
            'Nxy',
            'Temperature',
            'RF',
            'Failure Mode'], index=False)
        
        return df_input

    elif failure_type=='SDWCH_E':
        
        prop_list = list(df_input['Property ID'].drop_duplicates())

        prop_counter = 0
        print('Sandwich Failures (Element Based) are solving') 
        for i_prop in prop_list:
            prop_counter = prop_counter + 1
            df_input_mat_per_prop = df_input[df_input['Property ID'] == i_prop]
            df_input_mat = df_input_mat_per_prop.values
            df_input_mat = df_input_mat[:,2:14]
                
            
            wb.sheets['Sandwich Analysis'].range('C10').value = df_input_mat_per_prop['Facesheet Material'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C12').value = df_input_mat_per_prop['n1'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C13').value = df_input_mat_per_prop['n2'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C15').value = df_input_mat_per_prop['n4'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G10').value = df_input_mat_per_prop['Rx'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G11').value = df_input_mat_per_prop['Ry'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G14').value = df_input_mat_per_prop['Ramp radius A'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G15').value = df_input_mat_per_prop['Ramp radius C'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G16').value = df_input_mat_per_prop['Facesheet Material'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G17').value = df_input_mat_per_prop['Ramp Angle'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G18').value = df_input_mat_per_prop['Ramp Location'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K10').value = df_input_mat_per_prop['Panel Width'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K11').value = df_input_mat_per_prop['Stiffener Flange Width'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K12').value = df_input_mat_per_prop['Impactor Diameter'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K13').value = df_input_mat_per_prop['Impact Energy'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K14').value = df_input_mat_per_prop['Cut-off Dent Depth'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K17').value = df_input_mat_per_prop['Ribbon Direction'].iloc[0]
            wb.sheets['Sandwich Analysis'].api.Calculate()
            mater = wb.sheets['Sandwich Analysis'].range('C10').value
            plycount1 = wb.sheets['Sandwich Analysis'].range('C12').value
            plycount2 = wb.sheets['Sandwich Analysis'].range('C13').value * 2
            plycount3 = wb.sheets['Sandwich Analysis'].range('C15').value
            Clear_Range = "B22"
            
            
            comp3 = wb.macro('Layup_Gen_SS')
            comp3(mater, plycount1, plycount2, plycount3, Clear_Range, "Sandwich Analysis")
            
            top_stack = df_input_mat_per_prop['Top facesheet plies'].iloc[0]
            # Sandwich design
            total_stack = plycount1 + plycount2 + plycount3
            bot_fcsht = wb.sheets['Sandwich Analysis'].range('B'+str(22+int(top_stack)),'G'+str(22+int(total_stack)-1)).value
            wb.sheets['Sandwich Analysis'].range('B'+str(22+int(top_stack)+1)).value = bot_fcsht
            wb.sheets['Sandwich Analysis'].range('F22','F'+str(22+int(top_stack)-1)).value = 'Top Facesheet'
            wb.sheets['Sandwich Analysis'].range('F'+str(22+int(top_stack)+1),'F'+str(22+int(total_stack))).value = 'Bottom Facesheet'
            wb.sheets['Sandwich Analysis'].range('F'+str(22+int(top_stack))).value = 'Core'
            
            if df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-36-3.2-48 Core":
                matid_core = 58
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "Syncore 9782.1 Core":
                matid_core = 57
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-36-4.8-32 Core":
                matid_core = 59
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-10-4.8-96 Core":
                matid_core = 60
            wb.sheets['Sandwich Analysis'].range('C'+str(22+int(top_stack))).value = matid_core
            wb.sheets['Sandwich Analysis'].range('D'+str(22+int(top_stack))).value = df_input_mat_per_prop['Core Height'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('E'+str(22+int(top_stack))).value = 0
            wb.sheets['Sandwich Analysis'].api.Calculate()
            
            if len(df_input_mat) < 5000:
                repeat_copying = 1
            else:
                repeat_copying = np.ceil(len(df_input_mat)/5000)
            cnt_rows = 0
            df_output_mat = list()            
            
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Sandwich Analysis'].range('AG11').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Sandwich Analysis'].range('AT11','FD'+str(len(df_input_mat)+10-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Sandwich Analysis'].range('AT11','FD'+str(len(df_input_mat)+10-cnt_rows)).value
                else:
                    wb.sheets['Sandwich Analysis'].range('AG11').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Sandwich Analysis'].range('AT11','FD5010').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Sandwich Analysis'].range('AT11', 'FD5010').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat) >= 5000:
                    print('SDWCH (Elem.) '+str(np.round(i_copy/repeat_copying*100,0))+"/100 for prop "+str(i_prop))
   
            df_output_mat = np.array(df_output_mat)
            df_output_columns = wb.sheets['Sandwich Analysis'].range('AT10','FD10').value
            
                
            df_output_int = pd.DataFrame(df_output_mat,columns = df_output_columns)   
            if prop_counter == 1:
                df_output = pd.DataFrame(columns = df_output_columns)
            
            
            df_output = pd.concat([df_output,df_output_int], axis=0)
            print('SDWCH (Elem.) '+str(np.round(prop_counter/len(prop_list)*100,1))+"/100")
        df_input = df_input.reset_index(drop=True)    
        df_output = df_output.reset_index(drop=True)    
        df_input = pd.concat([df_input,df_output], axis=1)

            
        # df_input_new = 
        print('Sandwich Failures (Element Based) are solved')
        output2 = output_dir + '/Sandwich_Summary_All.csv'
        
        df_input.to_csv(output2, encoding='utf-8', index=False)
        return df_input  
    elif failure_type=='SDWCH_P':
        prop_counter = 0
        prop_list = list(df_input['Property ID'].drop_duplicates())      
        print('Sandwich Failures (Panel Based) are solving')
        for i_prop in prop_list:
            prop_counter = prop_counter + 1
            df_input_mat_per_prop = df_input[df_input['Property ID'] == i_prop]
            df_input_mat = df_input_mat_per_prop.values
            df_input_mat1 = df_input_mat[:,1:8]
            df_input_mat2 = df_input_mat[:,8:11]    
            
            wb.sheets['Sandwich Analysis'].range('C10').value = df_input_mat_per_prop['Facesheet Material'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C12').value = df_input_mat_per_prop['n1'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C13').value = df_input_mat_per_prop['n2'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('C15').value = df_input_mat_per_prop['n4'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G10').value = df_input_mat_per_prop['Rx'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G11').value = df_input_mat_per_prop['Ry'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G14').value = df_input_mat_per_prop['Ramp radius A'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G15').value = df_input_mat_per_prop['Ramp radius C'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G16').value = df_input_mat_per_prop['Facesheet Material'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G17').value = df_input_mat_per_prop['Ramp Angle'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('G18').value = df_input_mat_per_prop['Ramp Location'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K10').value = df_input_mat_per_prop['Panel Width'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K11').value = df_input_mat_per_prop['Stiffener Flange Width'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K12').value = df_input_mat_per_prop['Impactor Diameter'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K13').value = df_input_mat_per_prop['Impact Energy'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K14').value = df_input_mat_per_prop['Cut-off Dent Depth'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('K17').value = df_input_mat_per_prop['Ribbon Direction'].iloc[0]
            wb.sheets['Sandwich Analysis'].api.Calculate()
            mater = wb.sheets['Sandwich Analysis'].range('C10').value
            plycount1 = wb.sheets['Sandwich Analysis'].range('C12').value
            plycount2 = wb.sheets['Sandwich Analysis'].range('C13').value * 2
            plycount3 = wb.sheets['Sandwich Analysis'].range('C15').value
            Clear_Range = "B22"
            
            
            comp3 = wb.macro('Layup_Gen_SS')
            comp3(mater, plycount1, plycount2, plycount3, Clear_Range, "Sandwich Analysis")
            top_stack = df_input_mat_per_prop['Top facesheet plies'].iloc[0]
            
            # Sandwich design
            total_stack = plycount1 + plycount2 + plycount3
            bot_fcsht = wb.sheets['Sandwich Analysis'].range('B'+str(22+int(top_stack)),'G'+str(22+int(total_stack)-1)).value
            wb.sheets['Sandwich Analysis'].range('B'+str(22+int(top_stack)+1)).value = bot_fcsht
            wb.sheets['Sandwich Analysis'].range('F22','F'+str(22+int(top_stack)-1)).value = 'Top Facesheet'
            wb.sheets['Sandwich Analysis'].range('F'+str(22+int(top_stack)+1),'F'+str(22+int(total_stack))).value = 'Bottom Facesheet'
            wb.sheets['Sandwich Analysis'].range('F'+str(22+int(top_stack))).value = 'Core'
            
            if df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-36-3.2-48 Core":
                matid_core = 58
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "Syncore 9782.1 Core":
                matid_core = 57
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-36-4.8-32 Core":
                matid_core = 59
            elif df_input_mat_per_prop['Core Material'].iloc[0] == "HRH-10-4.8-96 Core":
                matid_core = 60
            wb.sheets['Sandwich Analysis'].range('C'+str(22+int(top_stack))).value = matid_core
            wb.sheets['Sandwich Analysis'].range('D'+str(22+int(top_stack))).value = df_input_mat_per_prop['Core Height'].iloc[0]
            wb.sheets['Sandwich Analysis'].range('E'+str(22+int(top_stack))).value = 0
            wb.sheets['Sandwich Analysis'].api.Calculate()
            
            if len(df_input_mat1) < 5000:
                repeat_copying = 1
            else:
                repeat_copying = np.ceil(len(df_input_mat1)/5000)
            cnt_rows = 0
            df_output_mat = list()            
            
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Sandwich Analysis'].range('Y11').value = df_input_mat1[cnt_rows:len(df_input_mat1)]
                    wb.sheets['Sandwich Analysis'].range('AP11').value = df_input_mat2[cnt_rows:len(df_input_mat2)]
                    wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Sandwich Analysis'].range('AT11','FD'+str(len(df_input_mat1)+10-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Sandwich Analysis'].range('AT11','FD'+str(len(df_input_mat1)+10-cnt_rows)).value
                else:
                    wb.sheets['Sandwich Analysis'].range('Y11').value = df_input_mat1[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Sandwich Analysis'].range('AP11').value = df_input_mat2[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Sandwich Analysis'].range('AT11','FD5010').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Sandwich Analysis'].range('AT11', 'FD5010').value
                    cnt_rows = cnt_rows + 5000
                if len(df_input_mat1) >= 5000:
                    print('SDWCH (Panel) '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
   
            df_output_mat = np.array(df_output_mat)
            df_output_columns = wb.sheets['Sandwich Analysis'].range('AT10','FD10').value
            
            # app.close()
            # app.quit()
            # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
            # print('Stresstoolbox Quit')
            
                
            df_output_int = pd.DataFrame(df_output_mat,columns = df_output_columns)   
            if prop_counter == 1:
                df_output =pd.DataFrame(columns = df_output_columns)
            
            
            df_output = pd.concat([df_output,df_output_int], axis=0)
            
            print('SDWCH (Panel) '+str(np.round(prop_counter/len(prop_list)*100,1))+"/100")
        # df_input_new = 
        df_input = df_input.reset_index(drop=True)
        df_output = df_output.reset_index(drop=True)  
        df_input = pd.concat([df_input,df_output], axis=1)
        print('Sandwich Failures (Panel Based) are solved')
        output2 = output_dir + '/Sandwich_Summary_Average.csv'
        
        df_input.to_csv(output2, encoding='utf-8', index=False)
        return df_input   
    
    elif failure_type=='ILSS':
        prop_counter = 0
        prop_list = list(df_input['Property ID'].drop_duplicates())      
        print('Interlaminar Shear Strength is solving')
        if analysis_type == "detailed sizing":
            del df_input['RF']
            del df_input['Critical Ply Number']
            del df_input['Critical Ply Direction']
        for i_prop in prop_list:
            prop_counter = prop_counter + 1
            df_input_mat_per_prop = df_input[df_input['Property ID'] == i_prop]
            df_input_mat = df_input_mat_per_prop.values
            df_input_prop = df_input_mat[:,1]
            df_input_case = df_input_mat[:,2]
            df_input_mat = df_input_mat[:,2:7]  
            
            wb.sheets['Interlaminar Shear'].range('C10').value = df_input_mat_per_prop['Material'].iloc[0]
            wb.sheets['Interlaminar Shear'].range('C12').value = df_input_mat_per_prop['n1'].iloc[0]
            wb.sheets['Interlaminar Shear'].range('C13').value = df_input_mat_per_prop['n2'].iloc[0]
            wb.sheets['Interlaminar Shear'].range('C14').value = df_input_mat_per_prop['n3'].iloc[0]
            wb.sheets['Interlaminar Shear'].range('C15').value = df_input_mat_per_prop['n4'].iloc[0]
            wb.sheets['Interlaminar Shear'].api.Calculate()
            
            mater = df_input_mat_per_prop['Material'].iloc[0]
            plycount1 = int(df_input_mat_per_prop['n1'].iloc[0])
            plycount2 = int(df_input_mat_per_prop['n2'].iloc[0]) +int(df_input_mat_per_prop['n3'].iloc[0])
            plycount3 = int(df_input_mat_per_prop['n4'].iloc[0])
            Clear_Range = "B22"
            
            comp3 = wb.macro('Layup_Gen_SS')
            # print([mater, plycount1, plycount2, plycount3, Clear_Range])
            comp3(mater, plycount1, plycount2, plycount3, Clear_Range, "Interlaminar Shear")
            
            # Composite design
            total_stack = plycount1 + plycount2 + plycount3
            wb.sheets['Interlaminar Shear'].range('F22','F'+str(int(total_stack+21))).value = 'Top Facesheet'
            wb.sheets['Interlaminar Shear'].api.Calculate()
            
            if len(df_input_mat) < 5000:
                repeat_copying = 1
            else:
                repeat_copying = np.ceil(len(df_input_mat)/5000)
            cnt_rows = 0
            df_output_mat = list()            
            
            for i_copy in list(range(int(repeat_copying))):
                if i_copy == list(range(int(repeat_copying)))[int(repeat_copying)-1]:
                    wb.sheets['Interlaminar Shear'].range('U11').value = df_input_mat[cnt_rows:len(df_input_mat)]
                    wb.sheets['Interlaminar Shear'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Interlaminar Shear'].range('AA11','AH'+str(len(df_input_mat)+10-cnt_rows)).value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interlaminar Shear'].range('AA11','AH'+str(len(df_input_mat)+10-cnt_rows)).value
                else:
                    wb.sheets['Interlaminar Shear'].range('U11').value = df_input_mat[i_copy*5000:(i_copy+1)*5000]
                    wb.sheets['Interlaminar Shear'].api.Calculate()
                    df_output_mat_debug = wb.sheets['Interlaminar Shear'].range('AA11','AH5010').value
                    df_output_mat_debug = np.array(df_output_mat_debug)
                    # while pd.isnull(list(df_output_mat_debug[:,1])).any() == True:
                    #     wb.sheets['Sandwich Analysis'].api.Calculate()
                    df_output_mat = df_output_mat + wb.sheets['Interlaminar Shear'].range('AA11', 'AH5010').value
                    cnt_rows = cnt_rows + 5000
                # if len(df_input_mat) >= 5000:
                #     print('ILSS '+str(np.round(i_copy/repeat_copying*100,0))+"/100")
   
            df_output_mat = np.array(df_output_mat)
            df_output_columns = wb.sheets['Interlaminar Shear'].range('AA10','AH10').value
            
            # app.close()
            # app.quit()
            # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
            # print('Stresstoolbox Quit')
            
            if prop_counter == 1:
                df_output =pd.DataFrame(columns = df_output_columns)
            
            if len(df_output_mat.shape) == 1:
                df_prop = pd.DataFrame({'Property ID':df_input_prop[0]},index=[0])
                df_case = pd.DataFrame({'Subcase ID':df_input_case[0]},index=[0])
                df_Full = pd.DataFrame({'Full Environment':df_output_mat[0]},index=[0])
                df_RF = pd.DataFrame({'RF':df_output_mat[1]},index=[0])
                df_cpn = pd.DataFrame({'Critical Ply Number':df_output_mat[2]},index=[0])
                df_cpd = pd.DataFrame({'Critical Ply Direction':df_output_mat[3]},index=[0])
                df_tXZ = pd.DataFrame({'τXZ':df_output_mat[4]},index=[0])     
                df_tYZ = pd.DataFrame({'τYZ':df_output_mat[5]},index=[0])     
                df_t13 = pd.DataFrame({'τ13':df_output_mat[6]},index=[0])     
                df_t23 = pd.DataFrame({'τ23':df_output_mat[7]},index=[0])     
                df_pro = pd.DataFrame({'τ23':df_output_mat[7]},index=[0])     
                df_output_int = pd.concat([df_prop,df_case,df_Full,df_RF,df_cpn,df_cpd,df_tXZ,df_tYZ,df_t13,df_t23], axis=1)
            
            else:
                df_prop = pd.DataFrame(df_input_prop,columns=['Property ID'])
                df_case = pd.DataFrame(df_input_case,columns=['Subcase ID'])
                df_output_int = pd.DataFrame(df_output_mat,columns = df_output_columns) 
                df_output_int =  pd.concat([df_prop,df_case,df_output_int],axis=1)
              
            
            
            df_output = pd.concat([df_output,df_output_int], axis=0)
            
            print('ILSS '+str(np.round(prop_counter/len(prop_list)*100,1))+"/100")
        # df_input_new = 
        # df_input = df_input.reset_index(drop=True)
        # df_output = df_output.reset_index(drop=True) 
        df_input=df_input.merge(df_output,on=['Property ID','Subcase ID'])
        df_input['RF']=df_input['RF'].astype(float)
        df_input = df_input.sort_values('RF', ascending=True)
        df_input = df_input.drop_duplicates('Property ID')
        # df_input = pd.concat([df_input,df_output], axis=1)
        print('Interlaminar Shear Strength is solved')
        if analysis_type == "detailed sizing":
            output2 = output_dir + '/Interlaminar_Shear_Strength_Final_RF_Check.csv'
            df_input = df_input[['Element ID',
            'Property ID',
            'Subcase ID',
            'Tx',
            'Ty',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'RF',
            'Critical Ply Number',
            'Critical Ply Direction'
            ]]
            df_input.to_csv(output2, encoding='utf-8', index=False)
        
        elif analysis_type == "final analysis":
            output2 = output_dir + '/Interlaminar_Shear_Strength.csv'
            df_input = df_input[['Element ID',
            'Property ID',
            'Subcase ID',
            'Tx',
            'Ty',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'RF',
            'Critical Ply Number',
            'Critical Ply Direction'
            ]]
            df_input.to_csv(output2, encoding='utf-8', index=False)
            
        return df_input       
    
#%% Create & fill sizedata directory
def create_fill_dir(df,failure_type,output_dir,cnt_1,prop_id,folder_type):
    sizedata_output_dir = output_dir + "\\"+folder_type
    try:
        os1.mkdir(sizedata_output_dir)
    except OSError as error:
        # print("sizedata folder already exists")
        a=2
    output3 = sizedata_output_dir + f'\\{failure_type}_{prop_id}_{cnt_1}_control.csv'
    df.to_csv(output3, encoding='utf-8',index=False)
    
#%% Sizer
def sizer(stress_toolbox_path,output_dir,sized_rows,failure_type):
    if failure_type == 'MtrStr':
        req_rf = 1.0
        
        sized_rows['RF_Most_Critical']=sized_rows['RF_Most_Critical'].astype(float)
        sized_rows_sorted = sized_rows.sort_values('RF_Most_Critical', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_2 = 0
        for data in sized_rows_sorted_skimmed.index:
            cnt_2 = cnt_2 + 1 
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['t [mm]'].iloc[data]
            ns1_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data]
            ns2_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] /sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] 
            rf_array = [sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data],sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data],sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data],sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data],sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]]
            while rf > req_rf:
                
                if rf-req_rf >0.1:
                    t = t - 0.1
                elif rf-req_rf <0.1:
                    t = t - 0.1
                if t < 1.0:
                    t = 1.0
                loads = [sized_rows_sorted_skimmed['Nx Average'].iloc[data],sized_rows_sorted_skimmed['Ny Average'].iloc[data],sized_rows_sorted_skimmed['Nxy Average'].iloc[data],sized_rows_sorted_skimmed['Mx Average'].iloc[data],sized_rows_sorted_skimmed['My Average'].iloc[data],sized_rows_sorted_skimmed['Mxy Average'].iloc[data]]
                dimensions = [t]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns1_ratio,ns2_ratio)     
                rf = np.min(rf_array[0:4])
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
                
                
                sized_rows_sorted_skimmed['t [mm]'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[4]
                sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] = rf_array[5]
                sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] = rf_array[6]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data] = rf_array[7]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] = rf_array[8]
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
                if t < 1.35:
                    break
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('MtrStr weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        for data in sized_rows_sorted_skimmed.index:
            cnt_2 = cnt_2 + 1 
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['t [mm]'].iloc[data]
            ns1_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data]
            ns2_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data]
            
            while rf < (req_rf):
                if req_rf-rf >0.1:
                    t = t + 0.1
                elif req_rf-rf <0.1:
                    t = t + 0.1
                if t < 1.0:
                    t = 1.0
                loads = [sized_rows_sorted_skimmed['Nx Average'].iloc[data],sized_rows_sorted_skimmed['Ny Average'].iloc[data],sized_rows_sorted_skimmed['Nxy Average'].iloc[data],sized_rows_sorted_skimmed['Mx Average'].iloc[data],sized_rows_sorted_skimmed['My Average'].iloc[data],sized_rows_sorted_skimmed['Mxy Average'].iloc[data]]
                dimensions = [t]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns1_ratio,ns2_ratio)
                # print(rf_array)
                rf = np.min(rf_array[0:4])
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
        
                sized_rows_sorted_skimmed['t [mm]'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[4]
                sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] = rf_array[5]
                sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] = rf_array[6]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data] = rf_array[7]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] = rf_array[8]
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('MtrStr RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        output2 = output_dir + '/Material_Strength_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', index=False)    
        return sized_rows_sorted_skimmed
    elif failure_type == 'DaDTS_W':
        req_rf = 1.0
        cnt_2 = 0
        sized_rows['RF_Most_Critical']=sized_rows['RF_Most_Critical'].astype(float)
        sized_rows_sorted = sized_rows.sort_values('RF_Most_Critical', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)

        for data in sized_rows_sorted_skimmed.index:
            cnt_2 = cnt_2 + 1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Panel Thickness (mm)'].iloc[data]
            ns1_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data]
            ns2_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] /sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] 
            rf_array = [sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data],sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data],sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data],sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data],sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]]
            while rf > req_rf:
                
                if rf-req_rf >0.1:
                    t = t - 0.1
                elif rf-req_rf <0.1:
                    t = t - 0.1
                if t < 1.0:
                    t = 1.0
                loads = [sized_rows_sorted_skimmed['Nx Average'].iloc[data],sized_rows_sorted_skimmed['Ny Average'].iloc[data],sized_rows_sorted_skimmed['Nxy Average'].iloc[data],sized_rows_sorted_skimmed['Mx Average'].iloc[data],sized_rows_sorted_skimmed['My Average'].iloc[data],sized_rows_sorted_skimmed['Mxy Average'].iloc[data]]
                dimensions = [t]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns1_ratio,ns2_ratio)     
                rf = np.min(rf_array[0:5])
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
                
                
                sized_rows_sorted_skimmed['Panel Thickness (mm)'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[4]
                sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] = rf_array[5]
                sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] = rf_array[6]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data] = rf_array[7]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] = rf_array[8]
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
                if t < 1.35:
                    break
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('DaDTS_W weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        for data in sized_rows_sorted_skimmed.index:
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Panel Thickness (mm)'].iloc[data]
            ns1_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data]
            ns2_ratio =  sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data]
            cnt_2 = cnt_2 + 1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            while rf < (req_rf):
                if req_rf-rf >0.1:
                    t = t + 0.1
                elif req_rf-rf <0.1:
                    t = t + 0.1
                if t < 1.0:
                    t = 1.0
                loads = [sized_rows_sorted_skimmed['Nx Average'].iloc[data],sized_rows_sorted_skimmed['Ny Average'].iloc[data],sized_rows_sorted_skimmed['Nxy Average'].iloc[data],sized_rows_sorted_skimmed['Mx Average'].iloc[data],sized_rows_sorted_skimmed['My Average'].iloc[data],sized_rows_sorted_skimmed['Mxy Average'].iloc[data]]
                dimensions = [t]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns1_ratio,ns2_ratio)
                rf = np.min(rf_array[0:4])
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
        
                sized_rows_sorted_skimmed['Panel Thickness (mm)'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises Z1'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF Average Von Mises Z2'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z1'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises Z2'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[4]
                sized_rows_sorted_skimmed['Average Von Mises Z1'].iloc[data] = rf_array[5]
                sized_rows_sorted_skimmed['Average Von Mises Z2'].iloc[data] = rf_array[6]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z1'].iloc[data] = rf_array[7]
                sized_rows_sorted_skimmed['N-Sigma Von Mises Z2'].iloc[data] = rf_array[8]
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('DaDTS_W RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        output2 = output_dir + '/Durability_Screening_Web_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', index=False)    
        return sized_rows_sorted_skimmed
    elif failure_type == 'BarStr':
        req_rf = 1.0
        cnt_2 = 0
        sized_rows['RF_Most_Critical']=sized_rows['RF_Most_Critical'].astype(float)
        sized_rows_sorted = sized_rows.sort_values('RF_Most_Critical', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        
        for data in sized_rows_sorted_skimmed.index:
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Dimension 1'].iloc[data]
            ns_ratio = sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data]
            width = sized_rows_sorted_skimmed['Dimension 2'].iloc[data]
            cnt_2 = cnt_2 + 1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            while rf > req_rf:
                
                if rf-req_rf > 0.1:
                    t = t - 0.2
                elif rf-req_rf < 0.1:
                    t = t - 0.2
                if t < 1.2:
                    t = 1.2
                loads = [sized_rows_sorted_skimmed['Axial Force'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A2'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B2'].iloc[data],sized_rows_sorted_skimmed['Shear Force 1'].iloc[data],sized_rows_sorted_skimmed['Shear Force 2'].iloc[data],sized_rows_sorted_skimmed['Torque'].iloc[data]]
                dimensions = [t,width]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns_ratio)    
                rf = rf_array[2]
                sized_rows_sorted_skimmed['Dimension 1'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data] = rf_array[4]
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
                if t < 1.35:
                    break
            
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('BarStr weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        for data in sized_rows_sorted_skimmed.index:
            cnt_2 = cnt_2 + 1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Dimension 1'].iloc[data]
            ns_ratio = sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data]
            width = sized_rows_sorted_skimmed['Dimension 2'].iloc[data]
            
            while rf < (req_rf):
                if req_rf-rf >0.1:
                    t = t + 0.2
                elif req_rf-rf <0.1:
                    t = t + 0.2
                if t < 1.2:
                    t = 1.2
                loads = [sized_rows_sorted_skimmed['Axial Force'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A2'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B2'].iloc[data],sized_rows_sorted_skimmed['Shear Force 1'].iloc[data],sized_rows_sorted_skimmed['Shear Force 2'].iloc[data],sized_rows_sorted_skimmed['Torque'].iloc[data]]
                dimensions = [t,width]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns_ratio)
                rf = rf_array[2]
                sized_rows_sorted_skimmed['Dimension 1'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises'].iloc[data] = rf_array[0]
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises'].iloc[data] = rf_array[1]
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[2]
                sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] = rf_array[3]
                sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data] = rf_array[4]
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            print('BarStr RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata") 
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        output2 = output_dir + '/Bar_Strength_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', index=False)      
        return sized_rows_sorted_skimmed
        
    elif failure_type == 'DaDTS_B':
        req_rf = 1.0
        sized_rows['RF_Most_Critical']=sized_rows['RF_Most_Critical'].astype(float)
        sized_rows_sorted = sized_rows.sort_values('RF_Most_Critical', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_2 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Dimension 1'].iloc[data]
            ns_ratio = sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data]
            width = sized_rows_sorted_skimmed['Dimension 2'].iloc[data]
            cnt_2 = cnt_2 +1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            while rf > req_rf:
                
                if rf-req_rf > 0.1:
                    t = t - 0.2
                elif rf-req_rf < 0.1:
                    t = t - 0.2
                if t < 1.2:
                    t = 1.2
                loads = [sized_rows_sorted_skimmed['Axial Force'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A2'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B2'].iloc[data],sized_rows_sorted_skimmed['Shear Force 1'].iloc[data],sized_rows_sorted_skimmed['Shear Force 2'].iloc[data],sized_rows_sorted_skimmed['Torque'].iloc[data]]
                dimensions = [float(t),float(width)]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns_ratio)     
                sized_rows_sorted_skimmed['Dimension 1'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises'].iloc[data] = rf_array[0] 
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises'].iloc[data] = rf_array[1] 
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[2] 
                sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] = rf_array[3] 
                sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data] = rf_array[4] 
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
                rf = rf_array[2]
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
                if t < 1.35:
                    break
            
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
            print('DaDTS_B weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
        for data in sized_rows_sorted_skimmed.index:
            rf = sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data]
            t = sized_rows_sorted_skimmed['Dimension 1'].iloc[data]
            width = sized_rows_sorted_skimmed['Dimension 2'].iloc[data]
            ns_ratio = sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] / sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data]
            cnt_2 = cnt_2 + 1
            srss_cols = sized_rows_sorted_skimmed.columns
            sizedata_df = pd.DataFrame(columns = list(srss_cols))
            sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
            while rf < (req_rf):
                if req_rf-rf >0.1:
                    t = t + 0.2
                elif req_rf-rf <0.1:
                    t = t + 0.2
                if t < 1.2:
                    t = 1.2
                loads = [sized_rows_sorted_skimmed['Axial Force'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment A2'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B1'].iloc[data],sized_rows_sorted_skimmed['Bending Moment B2'].iloc[data],sized_rows_sorted_skimmed['Shear Force 1'].iloc[data],sized_rows_sorted_skimmed['Shear Force 2'].iloc[data],sized_rows_sorted_skimmed['Torque'].iloc[data]]
                dimensions = [float(t),float(width)]
                allowables = [sized_rows_sorted_skimmed['Allowable'].iloc[data]]
                rf_array =  methods(loads,dimensions,allowables,failure_type,'sizing',ns_ratio)
                sized_rows_sorted_skimmed['Dimension 1'].iloc[data] = t
                sized_rows_sorted_skimmed['RF Average Von Mises'].iloc[data] = rf_array[0] 
                sized_rows_sorted_skimmed['RF N-Sigma Von Mises'].iloc[data] = rf_array[1] 
                sized_rows_sorted_skimmed['RF_Most_Critical'].iloc[data] = rf_array[2] 
                sized_rows_sorted_skimmed['Average Von Mises'].iloc[data] = rf_array[3] 
                sized_rows_sorted_skimmed['N-Sigma Von Mises'].iloc[data] = rf_array[4] 
                sizedata_df = pd.concat([sizedata_df,sized_rows_sorted_skimmed.iloc[data].to_frame().T],axis=0)
                rf = rf_array[2]
                # print(sized_rows_sorted_skimmed['Subcase ID'].iloc[data],sized_rows_sorted_skimmed['Property ID'].iloc[data],t,rf)
            print('DaDTS_B RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            create_fill_dir(sizedata_df,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        output2 = output_dir + '/Durability_Screening_Bar_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', index=False)      
        return sized_rows_sorted_skimmed 

    elif failure_type == 'StrCon':
        req_rf = 1.0
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows[sized_rows['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=False)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)

        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['t'].iloc[data]
            Sx= sized_rows_sorted_skimmed['Sx'].iloc[data]
            Sy= sized_rows_sorted_skimmed['Sy'].iloc[data]
            Sxy= sized_rows_sorted_skimmed['Sxy'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("StrCon weight reduction for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = sized_rows_sorted_skimmed['t'].iloc[data]
                n_min = 1.0
                
                n_options_del = np.arange(n_min,n_max,0.4) - n_min + 0.4

                if n_max - n_min < 0.4:
                    break
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                if n_max - n_min == 0.4:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                sized_row_options['t'] = sized_row_options['t']-n_options_del
                ###############
                
                sized_row_options=dataframe_arrangement(output_dir,sized_row_options,failure_type,"",analysis_type="detailed sizing")
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                
                
                if np.isnan(rf) == False:
                    t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 't'].min())
                    Sx =  float(df_output.loc[df_output['RF'] == rf]['Sx'])
                    Sy =  float(df_output.loc[df_output['RF'] == rf]['Sy'])
                    Sxy =  float(df_output.loc[df_output['RF'] == rf]['Sxy'])
                    rf_store = rf
                else:
                    rf = rf_store
                    # print(t1,rf)
                # if rf < req_rf:
                #     t1 =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 't'].max())
                #     rf =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'RF'].max())
                #     Sx =  float(df_output.loc[df_output['RF'] == rf]['Sx'])
                #     Sy =  float(df_output.loc[df_output['RF'] == rf]['Sy'])
                #     Sxy =  float(df_output.loc[df_output['RF'] == rf]['Sxy'])
                            
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")                     
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['t'].iloc[data] = t1  
            sized_rows_sorted_skimmed['Sx'].iloc[data] = Sx  
            sized_rows_sorted_skimmed['Sy'].iloc[data] = Sy  
            sized_rows_sorted_skimmed['Sxy'].iloc[data] = Sxy  
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['t'].iloc[data]
            Sx= sized_rows_sorted_skimmed['Sx'].iloc[data]
            Sy= sized_rows_sorted_skimmed['Sy'].iloc[data]
            Sxy= sized_rows_sorted_skimmed['Sxy'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            
            print("StrCon RF increase for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed) ))
            while rf < (req_rf ):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_min = sized_rows_sorted_skimmed['t'].iloc[data]
                n_max = 20
                    
                n_options_del = np.arange(n_min,n_max,0.4) - n_min + 0.4
                if n_max - n_min < 0.4 :
                    break
                if n_max - n_min == 0.4:
                    sized_row_options = sized_row
                
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                sized_row_options['t'] = sized_row_options['t']+n_options_del
                sized_row_options=dataframe_arrangement(output_dir,sized_row_options,failure_type,"",analysis_type="detailed sizing")
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                df_output['RF']=df_output['RF'].astype(float)
                if len(df_output) == 28:
                    break
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                if pd.isnull(rf) == False:
                    t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 't'].min())      
                    Sx =  float(df_output.loc[df_output['RF'] == rf]['Sx'])
                    Sy =  float(df_output.loc[df_output['RF'] == rf]['Sy'])
                    Sxy =  float(df_output.loc[df_output['RF'] == rf]['Sxy']) 
                else:
                    rf = rf_store
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break 
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['t'].iloc[data] = t1  
            sized_rows_sorted_skimmed['Sx'].iloc[data] = Sx  
            sized_rows_sorted_skimmed['Sy'].iloc[data] = Sy  
            sized_rows_sorted_skimmed['Sxy'].iloc[data] = Sxy  
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        
        output2 = output_dir + '/Stress_Concentration_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8',index=False)
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return sized_rows_sorted_skimmed

    elif failure_type == 'IrB2D':
        req_rf = 1.0
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows[sized_rows['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=False)
        sized_rows_sorted = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted[sized_rows_sorted['n2'] == 0] #metallic
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # sized_rows = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path) 
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            n1 = sized_rows_sorted_skimmed['n1'].iloc[data]
            t_10 = sized_rows_sorted_skimmed['n1'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter= 0
            print('IrB2D weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > req_rf+0.25:
                n_iter = n_iter + 1
                if t_10 < 11:
                    break
                sized_row = sized_rows_sorted_skimmed.iloc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_min = 10
                n_options_del = np.arange(n_min,n_max,2) - n_min + 2
                
                if n_max - n_min <= 2:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                    
                sized_row_options['n1'] = sized_row_options['n1'] - n_options_del
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,'rapid sizing')
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                # n1 =  float(df_output.loc[df_output['RF'].astype(float)*(-1) > (req_rf), 'n1'].min())   
                # print(df_output.loc[df_output['RF'] == rf*(-1)]['n1'])
                # print( rf*(-1))
                # print(df_output.loc[df_output['RF'] )
                if pd.isnull(rf) == False:
                    n1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])
                else:
                    rf = rf_store
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf
            sized_rows_sorted_skimmed['n1'].iloc[data] = n1
        df_input_metallic = sized_rows_sorted_skimmed
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            n1 = sized_rows_sorted_skimmed['n1'].iloc[data]
            rf_store = rf
            t_10 = sized_rows_sorted_skimmed['n1'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print('IrB2D RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < req_rf:
                sized_row = sized_rows_sorted_skimmed.iloc[[data]]
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 120
                n_options_del = np.arange(n_min,n_max,2) - n_min + 2
                if n_max - n_min <= 2:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))]) 
                    
                sized_row_options['n1'] = sized_row_options['n1'] + n_options_del
    
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                n1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf
            sized_rows_sorted_skimmed['n1'].iloc[data] = n1    
            # df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Element ID'] != sized_rows_sorted_skimmed['Element ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        df_input_metallic = sized_rows_sorted_skimmed
        df_input_metallic['Plate Thickness'] = (df_input_metallic['n1']+df_input_metallic['n2']+df_input_metallic['n3']+df_input_metallic['n4'])/10
        # df_input_metallic = pd.concat([df_input_metallic,sized_rows_sorted_skimmed])
        # df_input_metallic = df_input_metallic.reset_index(drop=True)
        
        ##
        sized_rows_sorted_skimmed = sized_rows_sorted[sized_rows_sorted['n2'] != 0] #composite
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # sized_rows = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_1 = 0
        end_iteration_flag = 0
        # app = xw.App(visible=False)
        # wb = xw.Book(stress_toolbox_path) 
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter= 0
            print('IrB2D weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > req_rf+0.25:
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])

                t_min = 1.2
                n_min = 2
                n_options_del = np.arange(n_min,n_max+1,1) - n_min

                if n_max - n_min == 0:
                    break
                # if len(n_options_del)
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options.loc[sized_row_options['n1'] < 2,'n1'] = 2
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options.loc[sized_row_options['n2'] < 2,'n2'] = 2
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options.loc[sized_row_options['n3'] < 2,'n3'] = 2
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                sized_row_options.loc[sized_row_options['n4'] < 2,'n4'] = 2
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])
                t2 =  float(df_output.loc[df_output['RF'] == rf]['n2'])
                t3 =  float(df_output.loc[df_output['RF'] == rf]['n3'])
                t4 =  float(df_output.loc[df_output['RF'] == rf]['n4'])
                t = (t1+t2+t3+t4)*0.184
                # print(t1)
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input_composite = sized_rows_sorted_skimmed
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            
            print('IrB2D RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < req_rf:
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = ((sized_rows_sorted_skimmed['n1'].iloc[data]+sized_rows_sorted_skimmed['n2'].iloc[data]+sized_rows_sorted_skimmed['n3'].iloc[data]+sized_rows_sorted_skimmed['n4'].iloc[data]) + float(inc))/10
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 40
                
                n_options_del = np.arange(n_min,n_max+1,1) - n_min
                if n_max - n_min <= 2:
                    break
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                # sized_row_options = sized_row_options.iloc[:,3:19]
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                # df_output = df_output.reset_index(drop=True)
                
                if len(df_output) == 28:
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])
                t2 =  float(df_output.loc[df_output['RF'] == rf]['n2'])
                t3 =  float(df_output.loc[df_output['RF'] == rf]['n3'])
                t4 =  float(df_output.loc[df_output['RF'] == rf]['n4'])
                t = (t1+t2+t3+t4)*0.184

                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4   
            # df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Element ID'] != sized_rows_sorted_skimmed['Element ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        df_input_composite = sized_rows_sorted_skimmed
        df_input_composite['Plate Thickness'] = (df_input_composite['n1']+df_input_composite['n2']+df_input_composite['n3']+df_input_composite['n4'])*0.184
        # df_input_composite = pd.concat([df_input_composite,sized_rows_sorted_skimmed])
        # df_input_composite = df_input_composite.reset_index(drop=True)
        
        df_input = pd.concat([df_input_metallic,df_input_composite])
        
        
        
        
        output2 = output_dir + '/Interrivet_Buckling_2D_sized.csv'

        df_input.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Applied Load [N/mm]',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness'], index=False)
        
        return df_input

    elif failure_type == 'IrB1D':
        req_rf = 1.0
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows[sized_rows['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=False)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # sized_rows = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path) 
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            n1 = sized_rows_sorted_skimmed['n1'].iloc[data]
            t_10 = sized_rows_sorted_skimmed['n1'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter= 0
            print('IrB1D weight reduction for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > req_rf+0.10:
                n_iter = n_iter + 1
                if t_10 < 14:
                    break
                sized_row = sized_rows_sorted_skimmed.iloc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_min = 12
                n_options_del = np.arange(n_min,n_max,2) - n_min + 2
                n_options_del = np.append(n_options_del,0)
                if n_max - n_min < 2:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                    
                sized_row_options['n1'] = sized_row_options['n1'] - n_options_del
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,'rapid sizing')

                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                n1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])  
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf
                sized_rows_sorted_skimmed['n1'].iloc[data] = n1
            df_input = sized_rows_sorted_skimmed
            df_input['Plate Thickness'] = (df_input['n1']+df_input['n2']+df_input['n3']+df_input['n4'])/10
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            n1 = sized_rows_sorted_skimmed['n1'].iloc[data]
            rf_store = rf
            t_10 = sized_rows_sorted_skimmed['n1'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print('IrB1D RF increase for property number: '+str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < req_rf:
                sized_row = sized_rows_sorted_skimmed.iloc[[data]]
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 120
                n_options_del = np.arange(n_min,n_max,2) - n_min + 2
                if n_max - n_min <= 2:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))]) 
                    
                sized_row_options['n1'] = sized_row_options['n1'] + n_options_del
    
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                n1 =  float(df_output.loc[df_output['RF'] == rf]['n1'])
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf
            sized_rows_sorted_skimmed['n1'].iloc[data] = n1    
            # df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Element ID'] != sized_rows_sorted_skimmed['Element ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        df_input = sized_rows_sorted_skimmed
        df_input = df_input.reset_index(drop=True)
        df_input['Plate Thickness'] = (df_input['n1']+df_input['n2']+df_input['n3']+df_input['n4'])/10
        # wb.close() 
        
        output2 = output_dir + '/Interrivet_Buckling_1D_sized.csv'
        df_input.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Nx',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness'], index=False)
        
        return sized_rows_sorted_skimmed

    elif failure_type == 'BuckOns':
        req_rf = 1.0
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=True)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("BuckOns weight reduction for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = min(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                # if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']:
                #     n_min = 3
                # elif sized_row['Material'].iloc[0] in ['IM7/M91 194 g/m^2','IM7/M91 145 g/m^2','AS4c/M21 T2 285 g/m^2']:
                n_min = 3
                
                n_options_del = np.arange(n_min,n_max,1) - n_min + 1

                if n_max - n_min < 1:
                    break
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                if n_max - n_min == 1:
                    sized_row_options = sized_row
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                    
                # if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']:
                #     sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                # elif sized_row['Material'].iloc[0] in ['IM7/M91 194 g/m^2','IM7/M91 145 g/m^2','AS4c/M21 T2 285 g/m^2']:
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                
                
                
                if np.isnan(rf) == True:
                    rf = float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'RF'].max())
                else:
                    t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                    t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                    t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                    t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                    # print(t1,rf)
                    rf_store = rf
                if rf < req_rf:
                    t1 =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'n1'].max())
                    t2 =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'n2'].max())
                    t3 =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'n3'].max())
                    t4 =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'n4'].max())
                    rf =  float(df_output.loc[df_output['RF'].astype(float) > 0.0, 'RF'].max())
                    
                if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ','7050-T7451 (L,LT) (3.0-4.0 in.) ' ]:    
                    t = (t1+t2+t3+t4)/10
                elif sized_row['Material'].iloc[0] == 'IM7/M91 194 g/m^2':
                    t = (t1+t2+t3+t4)*0.184
                elif sized_row['Material'].iloc[0] == 'IM7/M91 145 g/m^2':
                    t = (t1+t2+t3+t4)*0.132
                elif sized_row['Material'].iloc[0] == 'AS4c/M21 T2 285 g/m^2':
                    t = (t1+t2+t3+t4)*0.31            
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")                     
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            
            print("BuckOns RF increase for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf ):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ','7050-T7451 (L,LT) (3.0-4.0 in.) ']:
                    n_max = 40
                elif sized_row['Material'].iloc[0] in ['IM7/M91 194 g/m^2','IM7/M91 145 g/m^2','AS4c/M21 T2 285 g/m^2']:
                    n_max = 20
                    
                n_options_del = np.arange(n_min,n_max,1) - n_min + 1
                if n_max - n_min < 1 :
                    break
                if n_max - n_min == 1:
                    sized_row_options = sized_row
                
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ','7050-T7451 (L,LT) (3.0-4.0 in.) ']:
                    sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                elif sized_row['Material'].iloc[0] in ['IM7/M91 194 g/m^2','IM7/M91 145 g/m^2','AS4c/M21 T2 285 g/m^2']:
                    sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                    sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                    sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                    sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                df_output['RF']=df_output['RF'].astype(float)
                if len(df_output) == 28:
                    break
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                if sized_row['Material'].iloc[0] in ['2050-T84 (L,LT,45)  (3.0-4.0 in.) ','Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ','7050-T7451 (L,LT) (3.0-4.0 in.) ']:
                    t = (t1+t2+t3+t4)/10
                elif sized_row['Material'].iloc[0] == 'IM7/M91 194 g/m^2':
                    t = (t1+t2+t3+t4)*0.184
                elif sized_row['Material'].iloc[0] == 'IM7/M91 145 g/m^2':
                    t = (t1+t2+t3+t4)*0.132
                elif sized_row['Material'].iloc[0] == 'AS4c/M21 T2 285 g/m^2':
                    t = (t1+t2+t3+t4)*0.31            
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break 
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        
        output2 = output_dir + '/Buckling_Onset_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8',index=False)
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return sized_rows_sorted_skimmed
        
    elif failure_type == 'Crpl':
        req_rf = 1.0
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "INFO: Tensile load entered. RF HIGH."].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # wb = xw.Book(stress_toolbox_path) 
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            t = sized_rows_sorted_skimmed['t1 (mm)'].iloc[data]
            rf_store = rf
            t_store = t
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("Crpl weight reduction for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_max = sized_rows_sorted_skimmed['t1 (mm)'].iloc[data] - (n_iter-1)*3
                # if t_max > 4.0:
                #     # t_max = sized_rows_sorted_skimmed['t1 (mm)'].iloc[data] - (n_iter-1)*3
                #     t_min = t_max - (n_iter)*3
                # else:
                t_min = 1.2
                    # t_max = t_min + 0.4
                if t_min < 1.2:
                    t_min = 1.2
                if t_max - t_min <= 0.2:
                    break
                t_options = np.arange(t_min,t_max,0.2)
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(t_options)-1)))])
                sized_row_options = sized_row_options.reset_index(drop=True)
                # sized_row_options = sized_row.append([sized_row]*(len(t_options)-1),ignore_index=True)
                sized_row_options['t1 (mm)'] = pd.Series(t_options)
                # sized_row_options = sized_row_options.iloc[:,3:19]
                
                    # end_iteration_flag = 1
                # app = xw.App(visible=False)
                # wb = xw.Book(stress_toolbox_path)
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 't1 (mm)'].min())
                if np.isnan(rf):
                    rf = rf_store
                    t = t_store
                rf_store = rf
                t_store = t
                # if end_iteration_flag == 1:
                #     break
                # print(str(rf)+str(t))
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['t1 (mm)'].iloc[data] = t
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Element ID'] != sized_rows_sorted_skimmed['Element ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            t = sized_rows_sorted_skimmed['t1 (mm)'].iloc[data]
            rf_store = rf
            t_store = t
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print("Crpl RF increase for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = sized_rows_sorted_skimmed['t1 (mm)'].iloc[data] + float(inc)
                t_max = float(sized_rows_sorted_skimmed['b1 (mm)'].iloc[data])/5*2-0.2 + float(inc)
                inc = t_max - t_min
                t_options = np.arange(t_min,t_max,0.2)
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(t_options)-1)))])
                sized_row_options = sized_row_options.reset_index(drop=True)
                # sized_row_options = sized_row.append([sized_row]*(len(t_options)-1),ignore_index=True)
                sized_row_options['t1 (mm)'] = pd.Series(t_options)
                # sized_row_options = sized_row_options.iloc[:,3:19]

                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # app.quit()
                df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                df_output = df_output.reset_index(drop=True)
                
                if t_max - t_min <= 0.25 :
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 't1 (mm)'].min())
                if pd.isnull(rf) == True:
                    rf = rf_store
                    t = t_store
                    print('Bar parameters not suitable for crippling. Change width.')
                    break
                # if np.isnan(rf):
                #     rf = 0
                #     t = t_options[len(t_options)-1]
                rf_store = rf
                t_store = t
                # print(str(rf)+str(t))
                if rf < (req_rf):
                    print('Bar parameters not suitable for crippling. Change width.')
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['t1 (mm)'].iloc[data] = t
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Element ID'] != sized_rows_sorted_skimmed['Element ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        
        output2 = output_dir + '/Metallic_Crippling_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'Section',
            'Type',
            'b1 (mm)',
            'b2 (mm)',
            'b3 (mm)',
            'b4 (mm)',
            'b5 (mm)',
            't1 (mm)',
            't2 (mm)',
            't3 (mm)',
            't4 (mm)',
            't5 (mm)',
            'R (mm)',
            'Allowable basis',
            'Axial Force',
            'RF',
            'Remarks',
            'Applied Stress',
            'Fcc',
            'Fcc1',
            'Fcc2',
            'Fcc3',
            'Fcc4',
            'Fcy'], index=False)
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        return sized_rows_sorted_skimmed
        
        
    elif failure_type == 'LocBuck':
        req_rf = 1.0
        
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # wb = xw.Book(stress_toolbox_path) 
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("LocBuck weight reduction for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = min(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])

                t_min = 1.2
                n_min = 3
                n_options_del = np.arange(n_min,n_max,1) - n_min + 1

                if n_max == n_min:
                    break
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                if len(n_options_del) > 1:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                else:
                    sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del))))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].astype(float).min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].astype(float).min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].astype(float).min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].astype(float).min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].astype(float).min())
                t = (t1+t2+t3+t4)/10
                # print(t1)
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2,sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print("LocBuck RF increase for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = ((sized_rows_sorted_skimmed['n1'].iloc[data]+sized_rows_sorted_skimmed['n2'].iloc[data]+sized_rows_sorted_skimmed['n3'].iloc[data]+sized_rows_sorted_skimmed['n4'].iloc[data]) + float(inc))/10
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 40
                
                n_options_del = np.arange(n_min,n_max,1) - n_min + 1
                if n_max - n_min <= 2:
                    break
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                # sized_row_options = sized_row_options.iloc[:,3:19]
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                # df_output = df_output.reset_index(drop=True)
                
                if len(df_output) == 28:
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)/10

                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2,sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        output2 = output_dir + '/Local_Buckling_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', index=False)
        
        return sized_rows_sorted_skimmed
    
    elif failure_type == 'UNTCHD':
        req_rf = 1.0
        
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # del sized_rows_sorted_skimmed['Failure Type']
        # wb = xw.Book(stress_toolbox_path) 
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("UNTCHD weight reduction for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])

                t_min = 1.2
                n_min = 2
                n_options_del = np.arange(n_min,n_max+1,1) - n_min

                if n_max - n_min == 0:
                    break
                # if len(n_options_del)
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options.loc[sized_row_options['n1'] < 2,'n1'] = 2
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options.loc[sized_row_options['n2'] < 2,'n2'] = 2
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options.loc[sized_row_options['n3'] < 2,'n3'] = 2
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                sized_row_options.loc[sized_row_options['n4'] < 2,'n4'] = 2
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].astype(float).min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].astype(float).min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].astype(float).min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].astype(float).min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].astype(float).min())
                t = (t1+t2+t3+t4)*0.184
                # print(t1)
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print("UNTCHD RF increase for property number: " + str(sized_rows_sorted_skimmed['Property ID'].iloc[data]))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = ((sized_rows_sorted_skimmed['n1'].iloc[data]+sized_rows_sorted_skimmed['n2'].iloc[data]+sized_rows_sorted_skimmed['n3'].iloc[data]+sized_rows_sorted_skimmed['n4'].iloc[data]) + float(inc))/10
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 40
                
                n_options_del = np.arange(n_min,n_max+1,1) - n_min
                if n_max - n_min <= 2:
                    break
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                # sized_row_options = sized_row_options.iloc[:,3:19]
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                # df_output = df_output.reset_index(drop=True)
                
                if len(df_output) == 28:
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)*0.184

                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        output2 = output_dir + '/Unnotched_Strength_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'RF',
            'Failure Type2',
            'Cen',
            'Cbv'], index=False)
        
        return sized_rows_sorted_skimmed
    
    elif failure_type == 'ERES':
        req_rf = 1.0
        
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # del sized_rows_sorted_skimmed['Failure Type']
        # wb = xw.Book(stress_toolbox_path) 
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("ERES weight reduction for property number: " + str(int(sized_rows_sorted_skimmed['Property ID'].iloc[data])))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])

                t_min = 1.2
                n_min = 3
                n_options_del = np.arange(n_min,n_max+1,1) - n_min

                if n_max - n_min == 0:
                    break
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options.loc[sized_row_options['n1'] < 3,'n1'] = 3
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options.loc[sized_row_options['n2'] < 3,'n2'] = 3
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options.loc[sized_row_options['n3'] < 3,'n3'] = 3
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                sized_row_options.loc[sized_row_options['n4'] < 3,'n4'] = 3
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)*0.184
                # print(t1)
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print("ERES RF increase for property number: " + str(int(sized_rows_sorted_skimmed['Property ID'].iloc[data])))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = ((sized_rows_sorted_skimmed['n1'].iloc[data]+sized_rows_sorted_skimmed['n2'].iloc[data]+sized_rows_sorted_skimmed['n3'].iloc[data]+sized_rows_sorted_skimmed['n4'].iloc[data]) + float(inc))/10
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 40
                
                n_options_del = np.arange(n_min,n_max+1,1) - n_min 
                if n_max - n_min <= 2:
                    break
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                # sized_row_options = sized_row_options.iloc[:,3:19]
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                # df_output = df_output.reset_index(drop=True)
                
                if len(df_output) == 28:
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)*0.184

                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        output2 = output_dir + '/Edge_Residual_Strength_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Curvature',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'RF',
            'Critical Direction',
            'Compression Strain Allowable',
            'Tension Strain Allowable',
            'Cthickness',
            'Clayup',
            'Ccurvature',
            'Cdetectability',
            'Cen',
            'Cbv',
            'Applied Strain exx',
            'Applied Strain eyy',
            'Applied Strain gxy'], index=False)
        
        return sized_rows_sorted_skimmed    
    
    elif failure_type == 'TRES':
        req_rf = 1.0
        
        sized_rows_sorted = sized_rows.drop(sized_rows[sized_rows['RF'] == "RF=HIGH: Positive applied load"].index)
        sized_rows_sorted = sized_rows_sorted.drop(sized_rows_sorted[sized_rows_sorted['RF'] == "ERROR: Zero applied loads"].index)
        sized_rows_sorted['RF']=sized_rows_sorted['RF'].astype(float)
        sized_rows_sorted = sized_rows_sorted.sort_values('RF', ascending=True)
        sized_rows_sorted_skimmed = sized_rows_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        sized_rows_sorted_skimmed = sized_rows_sorted_skimmed.reset_index(drop=True)
        # del sized_rows_sorted_skimmed['Failure Type']
        # wb = xw.Book(stress_toolbox_path) 
        cnt_1 = 0
        cnt_2 = 0
        end_iteration_flag = 0 
        app = xw.App(visible=False)
        wb = xw.Book(stress_toolbox_path)
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            n_iter = 0
            print("TRES weight reduction for property number: " + str(int(sized_rows_sorted_skimmed['Property ID'].iloc[data])))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf > (req_rf+0.1):
                
                n_iter = n_iter + 1
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                n_max = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])

                t_min = 1.2
                n_min = 2
                n_options_del = np.arange(n_min,n_max+1,1) - n_min

                if n_max - n_min == 0:
                    break
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']-n_options_del
                sized_row_options.loc[sized_row_options['n1'] < 2,'n1'] = 2
                sized_row_options['n2'] = sized_row_options['n2']-n_options_del
                sized_row_options.loc[sized_row_options['n2'] < 2,'n2'] = 2
                sized_row_options['n3'] = sized_row_options['n3']-n_options_del
                sized_row_options.loc[sized_row_options['n3'] < 2,'n3'] = 2
                sized_row_options['n4'] = sized_row_options['n4']-n_options_del
                sized_row_options.loc[sized_row_options['n4'] < 2,'n4'] = 2
                
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)*0.184
                # print(t1)
                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            if pd.isnull(rf) == False:
                sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
                sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
                sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
                sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
                sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        cnt_1 = 0
        for data in sized_rows_sorted_skimmed.index:
            rf = float(sized_rows_sorted_skimmed['RF'].iloc[data])
            rf_store = rf
            t1= sized_rows_sorted_skimmed['n1'].iloc[data]
            t2= sized_rows_sorted_skimmed['n2'].iloc[data]
            t3= sized_rows_sorted_skimmed['n3'].iloc[data]
            t4= sized_rows_sorted_skimmed['n4'].iloc[data]
            inc = 0.0
            cnt_1 = cnt_1 + 1
            cnt_2 = cnt_2 + 1
            print("TRES RF increase for property number: " + str(int(sized_rows_sorted_skimmed['Property ID'].iloc[data])))
            print( str(cnt_1) + "/"+ str(len(sized_rows_sorted_skimmed)))
            while rf < (req_rf):
   
                sized_row = sized_rows_sorted_skimmed.loc[[data]]
                t_min = ((sized_rows_sorted_skimmed['n1'].iloc[data]+sized_rows_sorted_skimmed['n2'].iloc[data]+sized_rows_sorted_skimmed['n3'].iloc[data]+sized_rows_sorted_skimmed['n4'].iloc[data]) + float(inc))/10
                n_min = max(sized_rows_sorted_skimmed['n1'].iloc[data],sized_rows_sorted_skimmed['n2'].iloc[data],sized_rows_sorted_skimmed['n3'].iloc[data],sized_rows_sorted_skimmed['n4'].iloc[data])
                n_max = 40
                
                n_options_del = np.arange(n_min,n_max+1,1) - n_min 
                if n_max - n_min <= 2:
                    break
                
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options = pd.concat([sized_row,pd.concat(([sized_row]*(len(n_options_del)-1)))])
                # sized_row_options = sized_row.append([sized_row]*(len(n_options_del)-1),ignore_index=True)
                sized_row_options['n1'] = sized_row_options['n1']+n_options_del
                sized_row_options['n2'] = sized_row_options['n2']+n_options_del
                sized_row_options['n3'] = sized_row_options['n3']+n_options_del
                sized_row_options['n4'] = sized_row_options['n4']+n_options_del
                # sized_row_options = sized_row_options.iloc[:,3:19]
                df_output = stress_toolbox_bridge(stress_toolbox_path,output_dir,sized_row_options,failure_type,wb,"rapid sizing")
                # df_output = df_output.drop(df_output[df_output['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
                df_output['RF']=df_output['RF'].astype(float)
                # df_output = df_output.reset_index(drop=True)
                
                if len(df_output) == 28:
                    break
                rf = float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'RF'].min())
                t1 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n1'].min())
                t2 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n2'].min())
                t3 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n3'].min())
                t4 =  float(df_output.loc[df_output['RF'].astype(float) > (req_rf), 'n4'].min())
                t = (t1+t2+t3+t4)*0.184

                rf_store = rf
                create_fill_dir(df_output,failure_type,output_dir,cnt_2, sized_rows_sorted_skimmed['Property ID'].iloc[data],"sizedata")
                break
            sized_rows_sorted_skimmed['RF'].iloc[data] = rf  
            sized_rows_sorted_skimmed['n1'].iloc[data] = t1  
            sized_rows_sorted_skimmed['n2'].iloc[data] = t2  
            sized_rows_sorted_skimmed['n3'].iloc[data] = t3  
            sized_rows_sorted_skimmed['n4'].iloc[data] = t4
            df_input = sized_rows[(sized_rows['Subcase ID'] != sized_rows_sorted_skimmed['Subcase ID'].iloc[data])|(sized_rows['Property ID'] != sized_rows_sorted_skimmed['Property ID'].iloc[data])] 
        df_input = pd.concat([df_input,sized_rows_sorted_skimmed])
        df_input = df_input.reset_index(drop=True)
        
        # wb.close()  
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        output2 = output_dir + '/Transverse_Residual_Strength_sized.csv'
        sized_rows_sorted_skimmed.to_csv(output2, encoding='utf-8', header=[
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Elastic Modulus',
            'Panel Width (mm)',
            'Stiffener Flange Width (mm)',
            'Impactor Diameter (mm)',
            'Impactor Material',
            'Impact Energy (J)',
            'Cut-off Dent Depth (mm)',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'Mx Average',
            'My Average',
            'Mxy Average',
            'RF',
            'Failure Direction',
            'Applied exx',
            'Applied eyy',
            'Applied gxy'], index=False)
        
        return sized_rows_sorted_skimmed    
    

    
#%% RF Summary Table Backend
def rf_summary_table_backend(common_input_file_location,output_dir,failure_type,rf_table):
        
    RF_COL_LIST = ['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']
    T_COL_LIST = ['MtrStr Thickness','StrCon Thickness','IrB2D Thickness','BuckOns Thickness','UNTCHD Thickness','ERES Thickness','TRES Thickness','COH Thickness','ILSS Thickness','SDWCH Thickness','DaDTS_W Thickness']
    LC_COL_LIST = ['MtrStr Loadcase','StrCon Loadcase','IrB2D Loadcase','BuckOns Loadcase','UNTCHD Loadcase','ERES Loadcase','TRES Loadcase','COH Loadcase','ILSS Loadcase','SDWCH Loadcase','DaDTS_W Loadcase']
    RF_COL_LIST_BAR = ['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']
    T_COL_LIST_BAR = ['BarStr Thickness','IrB1D Thickness','Crpl Thickness','LocBuck Thickness','DaDTS_B Thickness']
    LC_COL_LIST_BAR = ['BarStr Loadcase','IrB1D Loadcase','Crpl Loadcase','LocBuck Loadcase','DaDTS_B Loadcase']
    FAIL_MODES_LIST = ['MtrStr','StrCon','IrB2D','BuckOns','UNTCHD','ERES','TRES','COH','ILSS','SDWCH','DaDTS_W']
    FAIL_MODES_LIST_BAR = ['BarStr', 'IrB1D', 'Crpl', 'LocBuck', 'DaDTS_B']
    
    if failure_type == 'MtrStr':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','t [mm]']], how='left', on='Property ID')
            
        rf_summary_current['MtrStr RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['MtrStr RF'], axis=1)
        rf_summary_current['MtrStr Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['MtrStr Loadcase'], axis=1)
        rf_summary_current['MtrStr Thickness'] = rf_summary_current.apply(lambda x : x['t [mm]'] if pd.isnull(x['t [mm]'])==False  else x['MtrStr Thickness'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t [mm]']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        
        rf_summary_current_mat = rf_summary_current.values
        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'DaDTS_W':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Panel Thickness (mm)']], how='left', on='Property ID')
        
        

        rf_summary_current['DaDTS_W RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['DaDTS_W RF'], axis=1)
        rf_summary_current['DaDTS_W Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['DaDTS_W Loadcase'], axis=1)
        rf_summary_current['DaDTS_W Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness (mm)'] if pd.isnull(x['Panel Thickness (mm)'])==False  else x['DaDTS_W Thickness'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Panel Thickness (mm)']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")        
    elif failure_type == 'BarStr':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
    
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Dimension 1']], how='left', on='Property ID')
        
        
    
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Dimension 1']
        rf_summary_current['BarStr RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['BarStr RF'], axis=1)
        rf_summary_current['BarStr Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['BarStr Loadcase'], axis=1)
        rf_summary_current['BarStr Thickness'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if np.isnan(x['Dimension 1'])==False  else x['BarStr Thickness'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Dimension 1']

        critical_thickness = np.max(rf_summary_current[T_COL_LIST_BAR], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST_BAR].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST_BAR].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST_BAR].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST_BAR[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)

        rf_summary_current_mat = rf_summary_current.values

        
        wb.sheets['Bar RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:20]
        # wb.sheets['Bar RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Bar RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:20]
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'DaDTS_B':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Dimension 1']], how='left', on='Property ID')
        
        
        
        rf_summary_current['DaDTS_B RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['DaDTS_B RF'], axis=1)
        rf_summary_current['DaDTS_B Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['DaDTS_B Loadcase'], axis=1)
        rf_summary_current['DaDTS_B Thickness'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if np.isnan(x['Dimension 1'])==False  else x['DaDTS_B Thickness'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Dimension 1']

        critical_thickness = np.max(rf_summary_current[T_COL_LIST_BAR], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST_BAR].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST_BAR].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST_BAR].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST_BAR[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)

        rf_summary_current_mat = rf_summary_current.values

        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        

        wb.sheets['Bar RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:20]
        # wb.sheets['Bar RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Bar RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:20]
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'StrCon':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','t']], how='left', on='Property ID')
        rf_summary_current['StrCon RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['StrCon RF'], axis=1)
        rf_summary_current['StrCon Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['StrCon Loadcase'], axis=1)
        rf_summary_current['StrCon Thickness'] = rf_summary_current.apply(lambda x : x['t'] if np.isnan(x['t'])==False  else x['StrCon Thickness'], axis=1)
                  
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t']
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values

        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]

        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")    
    elif failure_type == 'IrB2D':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=(rf_table_sorted['RF'].astype(float)**2)**0.5
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','Plate Thickness']], how='left', on='Property ID')
        
        rf_summary_current['IrB2D RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['IrB2D RF'], axis=1)
        rf_summary_current['IrB2D Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['IrB2D Loadcase'], axis=1)
        rf_summary_current['IrB2D Thickness'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if pd.isnull(x['Plate Thickness'])==False  else x['IrB2D Thickness'], axis=1)
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Plate Thickness']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'IrB1D':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=(rf_table_sorted['RF'].astype(float)**2)**0.5
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','Plate Thickness']], how='left', on='Property ID')
               
        rf_summary_current['IrB1D RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['IrB1D RF'], axis=1)
        rf_summary_current['IrB1D Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['IrB1D Loadcase'], axis=1)
        rf_summary_current['IrB1D Thickness'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if np.isnan(x['Plate Thickness'])==False  else x['IrB1D Thickness'], axis=1)
                
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Plate Thickness']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST_BAR], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST_BAR].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST_BAR].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST_BAR].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST_BAR[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)

        rf_summary_current_mat = rf_summary_current.values
            
    
            
        
        wb.sheets['Bar RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:20]
        # wb.sheets['Bar RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Bar RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:20]
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'BuckOns':
        app = xw.App(visible=True)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4','Material']], how='left', on='Property ID')
        
        
        rf_summary_current_metallic1 = rf_summary_current[rf_summary_current['Material'] == '2050-T84 (L,LT,45)  (3.0-4.0 in.) ' ]
        rf_summary_current_metallic2 = rf_summary_current[rf_summary_current['Material'] == 'Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']
        rf_summary_current_metallic3 = rf_summary_current[rf_summary_current['Material'] == '7050-T7451 (L,LT) (3.0-4.0 in.) ' ]
        rf_summary_current_metallic = pd.concat([rf_summary_current_metallic1,rf_summary_current_metallic2,rf_summary_current_metallic3],ignore_index=True,axis=0)
        rf_summary_current_metallic['Panel Thickness'] = (rf_summary_current_metallic['n1'] + rf_summary_current_metallic['n2'] + rf_summary_current_metallic['n3'] + rf_summary_current_metallic['n4'])/10
        
        rf_summary_current_M91_194 = rf_summary_current[rf_summary_current['Material'] == 'IM7/M91 194 g/m^2']
        rf_summary_current_M91_194['Panel Thickness'] = (rf_summary_current_M91_194['n1'] + rf_summary_current_M91_194['n2'] + rf_summary_current_M91_194['n3'] + rf_summary_current_M91_194['n4'])*0.184
            
        rf_summary_current_M91_145 = rf_summary_current[rf_summary_current['Material'] =='IM7/M91 145 g/m^2']
        rf_summary_current_M91_145['Panel Thickness'] = (rf_summary_current_M91_145['n1'] + rf_summary_current_M91_145['n2'] + rf_summary_current_M91_145['n3'] + rf_summary_current_M91_145['n4'])*0.132
            
        rf_summary_current_M21 = rf_summary_current[rf_summary_current['Material'] =='AS4c/M21 T2 285 g/m^2']
        rf_summary_current_M21['Panel Thickness'] = (rf_summary_current_M21['n1'] + rf_summary_current_M21['n2'] + rf_summary_current_M21['n3'] + rf_summary_current_M21['n4'])*0.31      
        
        rf_summary_current_BuckOnsThickness = pd.concat([rf_summary_current_metallic,rf_summary_current_M91_194,rf_summary_current_M91_145,rf_summary_current_M21],ignore_index=True,axis=0)
        rf_summary_current = rf_summary_current.merge(rf_summary_current_BuckOnsThickness[['Property ID','Panel Thickness']], how='left', on='Property ID')
        
        rf_summary_current['BuckOns RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['BuckOns RF'], axis=1)
        rf_summary_current['BuckOns Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['BuckOns Loadcase'], axis=1)
        rf_summary_current['BuckOns Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if pd.isnull(x['Panel Thickness'])==False  else x['BuckOns Thickness'], axis=1)
                
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
            
        
        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'Crpl':
        
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "INFO: Tensile load entered. RF HIGH."].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','t1 (mm)']], how='left', on='Property ID')
        
        rf_summary_current['Crpl RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['Crpl RF'], axis=1)
        rf_summary_current['Crpl Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['Crpl Loadcase'], axis=1)
        rf_summary_current['Crpl Thickness'] = rf_summary_current.apply(lambda x : x['t1 (mm)'] if np.isnan(x['t1 (mm)'])==False  else x['Crpl Thickness'], axis=1)
                
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t1 (mm)']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST_BAR], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST_BAR].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST_BAR].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST_BAR].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST_BAR[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)

        rf_summary_current_mat = rf_summary_current.values
            
   
        
        wb.sheets['Bar RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:20]
        # wb.sheets['Bar RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Bar RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:20]
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'LocBuck':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])/10

        rf_summary_current['LocBuck RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['LocBuck RF'], axis=1)
        rf_summary_current['LocBuck Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['LocBuck Loadcase'], axis=1)
        rf_summary_current['LocBuck Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['LocBuck Thickness'], axis=1)
                
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        critical_thickness = np.max(rf_summary_current[T_COL_LIST_BAR], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST_BAR].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST_BAR].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST_BAR].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST_BAR[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)

        rf_summary_current_mat = rf_summary_current.values

        wb.sheets['Bar RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:20]
        # wb.sheets['Bar RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Bar RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:20]   
        
        wb.save()
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'UNTCHD':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
    
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        
        rf_summary_current['UNTCHD RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['UNTCHD RF'], axis=1)
        rf_summary_current['UNTCHD Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['UNTCHD Loadcase'], axis=1)
        rf_summary_current['UNTCHD Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if pd.isnull(x['Panel Thickness'])==False  else x['UNTCHD Thickness'], axis=1)
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
            
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        
        wb.save()
        
        # app.quit()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'ERES':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Curvature not appropriate"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        rf_summary_current['ERES RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['ERES RF'], axis=1)
        rf_summary_current['ERES Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['ERES Loadcase'], axis=1)
        rf_summary_current['ERES Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if pd.isnull(x['Panel Thickness'])==False  else x['ERES Thickness'], axis=1)
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
            
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        
        wb.save()
        
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")    
        
    elif failure_type == 'TRES':
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Curvature not appropriate"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        rf_summary_current['TRES RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['TRES RF'], axis=1)
        rf_summary_current['TRES Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['TRES Loadcase'], axis=1)
        rf_summary_current['TRES Thickness'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if pd.isnull(x['Panel Thickness'])==False  else x['TRES Thickness'], axis=1)
    
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        critical_thickness = np.max(rf_summary_current[T_COL_LIST], axis=1)
        is_max = np.isclose(rf_summary_current[T_COL_LIST].values, critical_thickness.values[:, np.newaxis])
        
        rf_values = rf_summary_current[RF_COL_LIST].values
        masked_rf = np.where(is_max, rf_values, np.inf)
        
        min_RF_idx = np.argmin(masked_rf, axis=1)
        min_RF_val = np.min(masked_rf, axis=1)
        
        loadcase_values = rf_summary_current[LC_COL_LIST].values
        critical_Loadcase = loadcase_values[np.arange(len(loadcase_values)), min_RF_idx]
        
        rf_summary_current['Critical Thickness'] = critical_thickness
        rf_summary_current['Critical RF'] =  min_RF_val.astype(float)
        rf_summary_current['Critical Failure Mode'] = [FAIL_MODES_LIST[i] for i in min_RF_idx]
        rf_summary_current['Critical Loadcase'] = critical_Loadcase.astype(int)
        rf_summary_current_mat = rf_summary_current.values
        
        wb.sheets['Web RF Summary Backend'].range('A2').value = rf_summary_current_mat[:,0:38]
        # wb.sheets['Web RF Summary Backend'].range('E2').value = rf_summary_current_failures.values
        # wb.sheets['Web RF Summary Backend'].range('F2').value = rf_summary_current_mat[:,5:38]
        
        wb.save()
        
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()       
        
        
    
#%% RF Summary Table
def rf_summary_table(common_input_file_location,output_dir,failure_type,rf_table,sizing_flag,run_or_read_flag=None,wb=None):
    # app = xw.App(visible=False)
    # wb = xw.Book(common_input_file_location)
    if failure_type == 'MtrStr':
        # if run_or_read_flag == 0:
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)            
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        # print(rf_table_sorted_skimmed)
        
        # store loads for further sizing 
        if sizing_flag == 0 :
            wb.sheets['Web RF Summary'].range('F2','G9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='MtrStr')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','t [mm]']], how='left', on='Property ID')
        
        
        if sizing_flag == 0 :
            rf_summary_current['MtrStr RF'] = rf_summary_current['RF_Most_Critical']
            rf_summary_current['MtrStr Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t [mm]'] if x['t [mm]'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2:
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness (mm)']
            rf_summary_current['MtrStr RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['MtrStr RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['MtrStr RF'] if x['Critical Failure Mode']=='MtrStr' else x['Critical RF'], axis=1)
            rf_summary_current['MtrStr Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['MtrStr Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t [mm]'] if np.isnan(x['t [mm]'])==False  else x['Thickness [mm]'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t [mm]']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        # app.quit()
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        
        
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF_Most_Critical','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Most_Critical'],keep="first")
        rf_det_summary_current['MtrStr RF'] = rf_det_summary_current['RF_Most_Critical']
        rf_det_summary_current['MtrStr Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF_Most_Critical']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'DaDTS_W':
        # if run_or_read_flag == 0:
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        # print(rf_table_sorted_skimmed)
        
        # store loads for further sizing 
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('F2','G9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='DaDTS_W')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Panel Thickness (mm)']], how='left', on='Property ID')
        
        
        if sizing_flag == 0:
            rf_summary_current['DaDTS_W RF'] = rf_summary_current['RF_Most_Critical']
            rf_summary_current['DaDTS_W Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness (mm)'] if x['Panel Thickness (mm)'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness (mm)']
            rf_summary_current['DaDTS_W RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['DaDTS_W RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['DaDTS_W RF'] if x['Critical Failure Mode']=='DaDTS_W' else x['Critical RF'], axis=1)
            rf_summary_current['DaDTS_W Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['DaDTS_W Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness (mm)'] if np.isnan(x['Panel Thickness (mm)'])==False  else x['Thickness [mm]'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Panel Thickness (mm)']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        # app.quit()
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        
        
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF_Most_Critical','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Most_Critical'],keep="first")
        rf_det_summary_current['DaDTS_W RF'] = rf_det_summary_current['RF_Most_Critical']
        rf_det_summary_current['DaDTS_W Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF_Most_Critical']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")    
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'BarStr':
        # if run_or_read_flag == 0:
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        
        if sizing_flag == 0:
            wb.sheets['Bar RF Summary'].range('F2','G9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='BarStr')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Dimension 1']], how='left', on='Property ID')
        
        
        if sizing_flag == 0 :
            rf_summary_current['BarStr RF'] = rf_summary_current['RF_Most_Critical']
            rf_summary_current['BarStr Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if x['Dimension 1'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Dimension 1']
            rf_summary_current['BarStr RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['BarStr RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['BarStr RF'] if x['Critical Failure Mode']=='BarStr' else x['Critical RF'], axis=1)
            rf_summary_current['BarStr Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['BarStr Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if np.isnan(x['Dimension 1'])==False  else x['Thickness [mm]'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Dimension 1']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        
        wb.sheets['Bar RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Bar RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Bar RF Summary'].range('F2').value = rf_summary_current_mat[:,5:15]
        if sizing_flag == 0:
            wb.sheets['BSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF_Most_Critical','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Von_Misses'],keep="first")
        rf_det_summary_current['BarStr RF'] = rf_det_summary_current['RF_Most_Critical']
        rf_det_summary_current['BarStr Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF_Most_Critical']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Bar RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'DaDTS_B':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF_Most_Critical'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF_Most_Critical'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF_Most_Critical'].notna()]
        rf_table_sorted['RF_Most_Critical']=rf_table_sorted['RF_Most_Critical'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF_Most_Critical', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Bar RF Summary'].range('F2','G9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='DaDTS_B')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF_Most_Critical','Subcase ID','Dimension 1']], how='left', on='Property ID')
        
        
        if sizing_flag == 0:
            rf_summary_current['DaDTS_B RF'] = rf_summary_current['RF_Most_Critical']
            rf_summary_current['DaDTS_B Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if x['Dimension 1'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Dimension 1']
            rf_summary_current['DaDTS_B RF'] = rf_summary_current.apply(lambda x : x['RF_Most_Critical'] if np.isnan(x['RF_Most_Critical'])==False  else x['DaDTS_B RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['DaDTS_B RF'] if x['Critical Failure Mode']=='DaDTS_B' else x['Critical RF'], axis=1)
            rf_summary_current['DaDTS_B Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['DaDTS_B Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Dimension 1'] if np.isnan(x['Dimension 1'])==False  else x['Thickness [mm]'], axis=1)
            
        del rf_summary_current['RF_Most_Critical']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Dimension 1']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        
        wb.sheets['Bar RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Bar RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Bar RF Summary'].range('F2').value = rf_summary_current_mat[:,5:15]
        if sizing_flag == 0:
            wb.sheets['BSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF_Most_Critical','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Von_Misses'],keep="first")
        rf_det_summary_current['DaDTS_B RF'] = rf_det_summary_current['RF_Most_Critical']
        rf_det_summary_current['DaDTS_B Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF_Most_Critical']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Bar RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
   
    
    elif failure_type == 'StrCon':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('H2','I9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='StrCon')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','t']], how='left', on='Property ID')
        if sizing_flag == 0 :
            rf_summary_current['StrCon RF'] = rf_summary_current['RF']
            rf_summary_current['StrCon Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t'] if x['t'] >= x['Thickness [mm]'] else x['Thickness [mm]'],axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            rf_summary_current['StrCon RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False else x['StrCon RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['StrCon RF'] if x['Critical Failure Mode']=='StrCon' else x['Critical RF'], axis=1)  
            rf_summary_current['StrCon Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['RF'])==False else x['StrCon Loadcase'], axis=1)    
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t'] if pd.isnull(x['t'])==False else x['Thickness [mm]'], axis=1)          
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Von_Misses'],keep="first")
        rf_det_summary_current['StrCon RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['StrCon Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'IrB2D':
        # if run_or_read_flag == 0:
            # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=(rf_table_sorted['RF'].astype(float)**2)**0.5
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('J2','K9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='IrB2D')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','Plate Thickness']], how='left', on='Property ID')
        
        if sizing_flag == 0:
            rf_summary_current['Plate Thickness'].fillna(0.0, inplace=True)
            rf_summary_current['Thickness [mm]'].fillna(0.0, inplace=True)
            rf_summary_current['IrB2D RF'] = rf_summary_current['RF']
            rf_summary_current['IrB2D Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Plate Thickness'] = rf_summary_current['Plate Thickness'].astype(float)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if x['Plate Thickness'] >= x['Thickness [mm]'] else x['Thickness [mm]'],axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            rf_summary_current['IrB2D RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False else x['IrB2D RF'],axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['IrB2D RF'] if x['Critical Failure Mode']=='IrB2D' else x['Critical RF'],axis=1)
            rf_summary_current['IrB2D Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False else x['IrB2D Loadcase'],axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if np.isnan(x['Plate Thickness'])==False else x['Thickness [mm]'],axis=1)
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Plate Thickness']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Von_Misses'],keep="first")
        rf_det_summary_current['IrB2D RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['IrB2D Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'IrB1D':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=(rf_table_sorted['RF'].astype(float)**2)**0.5
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Bar RF Summary'].range('H2','I9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='IrB1D')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','Plate Thickness']], how='left', on='Property ID')
        
        if sizing_flag == 0 :
            rf_summary_current['Plate Thickness'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'].fillna(0.0, inplace=True)
            rf_summary_current['IrB1D RF'] = rf_summary_current['RF']
            rf_summary_current['IrB1D Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Plate Thickness'] = rf_summary_current['Plate Thickness'].astype(float)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if x['Plate Thickness'] > x['Thickness [mm]'] else x['Thickness [mm]'],axis=1)
        elif sizing_flag == 1 or sizing_flag == 2:
            rf_summary_current['IrB1D RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False else x['IrB1D RF'],axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['IrB1D RF'] if x['Critical Failure Mode']=='IrB1D' else x['Critical RF'],axis=1)
            rf_summary_current['IrB1D Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False else x['IrB1D Loadcase'],axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Plate Thickness'] if pd.isnull(x['Plate Thickness'])==False else x['Thickness [mm]'],axis=1)
        
        
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['Plate Thickness']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
    
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        
        wb.sheets['Bar RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Bar RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Bar RF Summary'].range('F2').value = rf_summary_current_mat[:,5:15]
        if sizing_flag == 0:
            wb.sheets['BSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        rf_table_sorted_top10 = rf_table_sorted_top10.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['IrB1D RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['IrB1D Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Bar RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'BuckOns':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=True)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('L2','M9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='BuckOns')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            # loads_summary_current_updated=pd.concat([pd.DataFrame(np.full(shape=len(loads_summary_current_updated),fill_value='BuckOns')),loads_summary_current_updated],axis=1)
            # loads_summary_current_updated['failure type'] = 'BuckOns'
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4','Material']], how='left', on='Property ID')
        
        
        rf_summary_current_metallic1 = rf_summary_current[rf_summary_current['Material'] == '2050-T84 (L,LT,45)  (3.0-4.0 in.) ' ]
        rf_summary_current_metallic2 = rf_summary_current[rf_summary_current['Material'] == 'Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']
        rf_summary_current_metallic3 = rf_summary_current[rf_summary_current['Material'] == '7050-T7451 (L,LT) (3.0-4.0 in.) ' ]
        rf_summary_current_metallic = pd.concat([rf_summary_current_metallic1,rf_summary_current_metallic2,rf_summary_current_metallic3],ignore_index=True,axis=0)
        rf_summary_current_metallic['Panel Thickness'] = (rf_summary_current_metallic['n1'] + rf_summary_current_metallic['n2'] + rf_summary_current_metallic['n3'] + rf_summary_current_metallic['n4'])/10
        
        rf_summary_current_M91_194 = rf_summary_current[rf_summary_current['Material'] == 'IM7/M91 194 g/m^2']
        rf_summary_current_M91_194['Panel Thickness'] = (rf_summary_current_M91_194['n1'] + rf_summary_current_M91_194['n2'] + rf_summary_current_M91_194['n3'] + rf_summary_current_M91_194['n4'])*0.184
            
        rf_summary_current_M91_145 = rf_summary_current[rf_summary_current['Material'] =='IM7/M91 145 g/m^2']
        rf_summary_current_M91_145['Panel Thickness'] = (rf_summary_current_M91_145['n1'] + rf_summary_current_M91_145['n2'] + rf_summary_current_M91_145['n3'] + rf_summary_current_M91_145['n4'])*0.132
            
        rf_summary_current_M21 = rf_summary_current[rf_summary_current['Material'] =='AS4c/M21 T2 285 g/m^2']
        rf_summary_current_M21['Panel Thickness'] = (rf_summary_current_M21['n1'] + rf_summary_current_M21['n2'] + rf_summary_current_M21['n3'] + rf_summary_current_M21['n4'])*0.31      
        
        rf_summary_current_BuckOnsThickness = pd.concat([rf_summary_current_metallic,rf_summary_current_M91_194,rf_summary_current_M91_145,rf_summary_current_M21],ignore_index=True,axis=0)
        rf_summary_current = rf_summary_current.merge(rf_summary_current_BuckOnsThickness[['Property ID','Panel Thickness']], how='left', on='Property ID')
        
        if sizing_flag == 0:
            rf_summary_current['BuckOns RF'] = rf_summary_current['RF']
            rf_summary_current['BuckOns Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['BuckOns RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['BuckOns RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['BuckOns RF'] if x['Critical Failure Mode']=='BuckOns' else x['Critical RF'], axis=1)
            rf_summary_current['BuckOns Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['BuckOns Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                # print("concat")
        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        # rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['BuckOns RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['BuckOns Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'Crpl':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: xi < 0.4. Check inputs."].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "INFO: Tensile load entered. RF HIGH."].index)
        
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Bar RF Summary'].range('J2','K9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='Crpl')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','t1 (mm)']], how='left', on='Property ID')
        
        if sizing_flag == 0:
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Crpl RF'] = rf_summary_current['RF']
            rf_summary_current['Crpl Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t1 (mm)'] if x['t1 (mm)'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['t1 (mm)']   
            rf_summary_current['Crpl RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['Crpl RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['Crpl RF'] if x['Critical Failure Mode']=='Crpl' else x['Critical RF'], axis=1)
            rf_summary_current['Crpl Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['Crpl Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['t1 (mm)'] if np.isnan(x['t1 (mm)'])==False  else x['Thickness [mm]'], axis=1)
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['t1 (mm)']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        # if sizing_flag == 0:
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
            
        
        wb.sheets['Bar RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Bar RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Bar RF Summary'].range('F2').value = rf_summary_current_mat[:,5:15]
        if sizing_flag == 0:
            wb.sheets['BSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        
        #
        rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        rf_table_sorted_top10 = rf_table_sorted_top10.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['Crpl RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['Crpl Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Bar RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'LocBuck':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Bar RF Summary'].range('L2','M9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='LocBuck')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])/10

        if sizing_flag == 0:
            rf_summary_current['LocBuck RF'] = rf_summary_current['RF']
            rf_summary_current['LocBuck Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['LocBuck RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['LocBuck RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['LocBuck RF'] if x['Critical Failure Mode']=='LocBuck' else x['Critical RF'], axis=1)
            rf_summary_current['LocBuck Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['LocBuck Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
            
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','BarStr RF','IrB1D RF','Crpl RF','LocBuck RF','DaDTS_B RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        # if sizing_flag == 0:
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                
        
        wb.sheets['Bar RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Bar RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Bar RF Summary'].range('F2').value = rf_summary_current_mat[:,5:15]   
        if sizing_flag == 0:
            wb.sheets['BSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        
        # rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['LocBuck RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['LocBuck Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Bar RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    elif failure_type == 'UNTCHD':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('N2','O9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='UNTCHD')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        
        if sizing_flag == 0 :
            rf_summary_current['UNTCHD RF'] = rf_summary_current['RF']
            rf_summary_current['UNTCHD Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2:
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['UNTCHD RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['UNTCHD RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['UNTCHD RF'] if x['Critical Failure Mode']=='UNTCHD' else x['Critical RF'], axis=1)
            rf_summary_current['UNTCHD Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['UNTCHD Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
        
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
               
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        
        rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")    
        rf_table_sorted_top10 = rf_table_sorted_top10.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['UNTCHD RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['UNTCHD Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
    elif failure_type == 'ERES':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Curvature not appropriate"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('P2','Q9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='ERES')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        if sizing_flag == 0 :
            rf_summary_current['ERES RF'] = rf_summary_current['RF']
            rf_summary_current['ERES Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2:
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['ERES RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['ERES RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['ERES RF'] if x['Critical Failure Mode']=='ERES' else x['Critical RF'], axis=1)
            rf_summary_current['ERES Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['ERES Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
        
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
               
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
            
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['ERES RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['ERES Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        
    elif failure_type == 'TRES':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Curvature not appropriate"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('R2','S9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='TRES')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        if sizing_flag == 0:
            rf_summary_current['TRES RF'] = rf_summary_current['RF']
            rf_summary_current['TRES Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2 :
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['TRES RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['TRES RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['TRES RF'] if x['Critical Failure Mode']=='TRES' else x['Critical RF'], axis=1)
            rf_summary_current['TRES Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['TRES Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
        
        
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
                               
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
            
        rf_table_sorted_top10 = rf_table_sorted.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['TRES RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['TRES Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        
    elif failure_type == 'COH':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF=HIGH: Positive applied load"].index)
        rf_table_sorted = rf_table_sorted.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('T2','U9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='COH')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID']], how='left', on='Property ID')
        if sizing_flag == 0:
            rf_summary_current['COH RF'] = rf_summary_current['RF']
            rf_summary_current['COH Loadcase'] = rf_summary_current['Subcase ID']
        elif sizing_flag == 1 or sizing_flag == 2 :
            rf_summary_current['COH RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False else x['COH RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['COH RF'] if x['Critical Failure Mode']=='COH' else x['Critical RF'], axis=1)  
            rf_summary_current['COH Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['RF'])==False else x['COH Loadcase'], axis=1)          
            
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        if sizing_flag == 0 or sizing_flag == 2 :
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
                
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':rf_summary_current.columns[j[0][0]+4].split(" ")[0]},ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                # rf_summary_current_failures = rf_summary_current_failures.append({'failure type':''},ignore_index=True)
        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        # wb.save()
        
        #
        rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first") 
        rf_table_sorted_top10 = rf_table_sorted_top10.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF_Von_Misses'],keep="first")
        rf_det_summary_current['COH RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['COH Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")        
        


        
    elif failure_type == 'SDWCH_E':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Sandwich RF Summary')
        
        # Intracell Buckling Top Facesheet
        wb.sheets['Sandwich RF Summary'].range('K2','L9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Intracell Buckling'] == "HIGH"].index)
        rf_table_sorted['RF Intracell Buckling'] = rf_table_sorted['RF Intracell Buckling'].astype(float)
        rf_table_sorted =  rf_table_sorted.sort_values('RF Intracell Buckling', ascending=True)
        rf_table_sorted = rf_table_sorted.drop(rf_table_sorted[rf_table_sorted['RF Intracell Buckling'] == "HIGH"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Intracell Buckling'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Intracell Buckling']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Intracell Buckling','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Intracell Buckling RF Top'] = rf_summary_current['RF Intracell Buckling']
        rf_summary_current['Intracell Buckling Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Intracell Buckling']
        del rf_summary_current['Subcase ID']
        
        # Intracell Buckling Bottom Facesheet
        wb.sheets['Sandwich RF Summary'].range('W2','X9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Intracell Buckling.1'] == "HIGH"].index)
        rf_table_sorted['RF Intracell Buckling.1'] = rf_table_sorted['RF Intracell Buckling.1'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Intracell Buckling.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Intracell Buckling.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Intracell Buckling.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Intracell Buckling.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Intracell Buckling RF Bottom'] = rf_summary_current['RF Intracell Buckling.1']
        rf_summary_current['Intracell Buckling Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Intracell Buckling.1']
        del rf_summary_current['Subcase ID']
        
        # Shear Crimping Top
        wb.sheets['Sandwich RF Summary'].range('M2','N9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Shear Crimping'] == "HIGH"].index)
        rf_table_sorted['RF Shear Crimping'] = rf_table_sorted['RF Shear Crimping'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Shear Crimping', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Shear Crimping'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Shear Crimping']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Shear Crimping','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Shear Crimping RF Top'] = rf_summary_current['RF Shear Crimping'].astype(float)
        rf_summary_current['Shear Crimping Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Shear Crimping']
        del rf_summary_current['Subcase ID']
        
        # Shear Crimping Bottom
        wb.sheets['Sandwich RF Summary'].range('Y2','Z9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Shear Crimping.1'] == "HIGH"].index)
        rf_table_sorted['RF Shear Crimping.1'] = rf_table_sorted['RF Shear Crimping.1'].astype(float)
        rf_table_sorted =  rf_table_sorted.sort_values('RF Shear Crimping.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Shear Crimping.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Shear Crimping.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Shear Crimping.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Shear Crimping RF Bottom'] = rf_summary_current['RF Shear Crimping.1'].astype(float)
        rf_summary_current['Shear Crimping Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Shear Crimping.1']
        del rf_summary_current['Subcase ID']
        
        # ILSS Top
        wb.sheets['Sandwich RF Summary'].range('O2','P9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF ILSS'] == "HIGH"].index)
        rf_table_sorted['RF ILSS'] = rf_table_sorted['RF ILSS'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF ILSS', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF ILSS'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF ILSS']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF ILSS','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['ILSS-SDWCH RF Top'] = rf_summary_current['RF ILSS']
        rf_summary_current['ILSS-SDWCH Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF ILSS']
        del rf_summary_current['Subcase ID']
        
        # ILSS Bottom
        wb.sheets['Sandwich RF Summary'].range('AA2','AB9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF ILSS.1'] == "HIGH"].index)
        rf_table_sorted['RF ILSS.1'] = rf_table_sorted['RF ILSS.1'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF ILSS.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF ILSS.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF ILSS.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF ILSS.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['ILSS-SDWCH RF Bottom'] = rf_summary_current['RF ILSS.1']
        rf_summary_current['ILSS-SDWCH Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF ILSS.1']
        del rf_summary_current['Subcase ID']
        
        # UNTCHD-SDWCH Top
        wb.sheets['Sandwich RF Summary'].range('Q2','R9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Unnotched'] == "HIGH"].index)
        rf_table_sorted['RF Unnotched'] = rf_table_sorted['RF Unnotched'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Unnotched', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Unnotched'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Unnotched']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Unnotched','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['UNTCHD-SDWCH RF Top'] = rf_summary_current['RF Unnotched']
        rf_summary_current['UNTCHD-SDWCH Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Unnotched']
        del rf_summary_current['Subcase ID']
        
        # UNTCHD-SDWCH Bottom
        wb.sheets['Sandwich RF Summary'].range('AC2','AD9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Unnotched.1'] == "HIGH"].index)
        rf_table_sorted['RF Unnotched.1'] = rf_table_sorted['RF Unnotched.1'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Unnotched.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Unnotched.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Unnotched.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Unnotched.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['UNTCHD-SDWCH RF Bottom'] = rf_summary_current['RF Unnotched.1']
        rf_summary_current['UNTCHD-SDWCH Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Unnotched.1']
        del rf_summary_current['Subcase ID']
        
        # Unfolding (Ramp)
        wb.sheets['Sandwich RF Summary'].range('AK2','AL9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['Minimum RF.3'] == "HIGH"].index)
        rf_table_sorted['Minimum RF.3'] = rf_table_sorted['Minimum RF.3'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('Minimum RF.3', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['Minimum RF.3'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','Minimum RF.3']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','Minimum RF.3','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Unfolding RF'] = rf_summary_current['Minimum RF.3']
        rf_summary_current['Unfolding Loadcase'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['Minimum RF.3']
        del rf_summary_current['Subcase ID']
        
        # Core Shear
        wb.sheets['Sandwich RF Summary'].range('AE2','AF9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Core Shear Strength'] == "HIGH"].index)
        rf_table_sorted['RF Core Shear Strength'] = rf_table_sorted['RF Core Shear Strength'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Core Shear Strength', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Core Shear Strength'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Core Shear Strength']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Core Shear Strength','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Core Shear RF'] = rf_summary_current['RF Core Shear Strength']
        rf_summary_current['Core Shear Loadcase'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Core Shear Strength']
        del rf_summary_current['Subcase ID']
        
        # Core Crushing
        wb.sheets['Sandwich RF Summary'].range('AI2','AJ9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Core Crushing'] == "HIGH"].index)
        rf_table_sorted['RF Core Crushing'] = rf_table_sorted['RF Core Crushing'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Core Crushing', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Core Crushing'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Core Crushing']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Core Crushing','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Core Crushing RF'] = rf_summary_current['RF Core Crushing']
        rf_summary_current['Core Crushing Loadcase'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Core Crushing']
        del rf_summary_current['Subcase ID']
        
        # Flatwise
        wb.sheets['Sandwich RF Summary'].range('AG2','AH9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Flatwise'] == "HIGH"].index)
        rf_table_sorted['RF Flatwise'] = rf_table_sorted['RF Flatwise'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF Flatwise', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Flatwise'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Flatwise']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Flatwise','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Flatwise RF'] = rf_summary_current['RF Flatwise']
        rf_summary_current['Flatwise Loadcase'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Flatwise']
        del rf_summary_current['Subcase ID']
        
        # extreme
        wb.sheets['Sandwich RF Summary'].range('B2','F9999').clear_contents()
        rf_summary_only_rfs = rf_summary_current[['Wrinkling RF Top','Wrinkling RF Bottom','TRES-SDWCH RF Top','TRES-SDWCH RF Bottom',
                                                  'Intracell Buckling RF Top','Intracell Buckling RF Bottom',
                                                  'Shear Crimping RF Top','Shear Crimping RF Bottom','ILSS-SDWCH RF Top',
                                                  'ILSS-SDWCH RF Bottom','UNTCHD-SDWCH RF Top','UNTCHD-SDWCH RF Bottom',
                                                  'Unfolding RF','Core Shear RF','Core Crushing RF','Flatwise RF']]
        rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
        rf_summary_current_mat = rf_summary_current.values
        
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        rf_summary_current_regions = pd.DataFrame(columns=['regions'])
        failure_region_cross = pd.DataFrame([])
        
        failure_region_cross_dict = {'Wrinkling':'Facesheet','TRES-SDWCH':'Facesheet','Intracell Buckling':'Facesheet','Intracell Buckling':'Facesheet',
        'Shear Crimping':'Facesheet','Shear Crimping':'Facesheet','ILSS-SDWCH':'Facesheet',
        'ILSS-SDWCH':'Facesheet','UNTCHD-SDWCH':'Facesheet','UNTCHD-SDWCH':'Facesheet',
        'Unfolding':'Ramp','Core Shear':'Core','Core Crushing':'Core','Flatwise':'Core'}
        
        failure_region_cross = pd.concat([pd.DataFrame(failure_region_cross_dict.keys(),columns=['failure type']),pd.DataFrame(failure_region_cross_dict.values(),columns=['region'])],axis=1)
        
        
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+3].split(" RF")[0]],columns=['failure type'])],ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
            
        rf_summary_current_failures = rf_summary_current_failures.merge(failure_region_cross, how='left', on='failure type')
        
        wb.sheets['Sandwich RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Sandwich RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Sandwich RF Summary'].range('G2').value = rf_summary_current_mat[:,6:]
        
        wb.save()
        # Comm. with Web RF Summary
        sdwch_overall_rf_summary = pd.read_excel(common_input_file_location, sheet_name='Sandwich RF Summary')
        sdwch_overall_rf_summary = sdwch_overall_rf_summary[['Property ID','Critical RF','Critical Loadcase']]
        sdwch_overall_rf_summary['SDWCH RF.1'] = sdwch_overall_rf_summary['Critical RF']
        sdwch_overall_rf_summary['SDWCH Loadcase.1'] = sdwch_overall_rf_summary['Critical Loadcase']
        del sdwch_overall_rf_summary['Critical RF']
        del sdwch_overall_rf_summary['Critical Loadcase']
        
        rf_summary_current_web = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current_web = rf_summary_current_web.merge(sdwch_overall_rf_summary[[
            'Property ID','SDWCH RF.1','SDWCH Loadcase.1']], how='left', on='Property ID')
        
        rf_summary_current_web['SDWCH RF'] = rf_summary_current_web['SDWCH RF.1']
        rf_summary_current_web['SDWCH Loadcase'] = rf_summary_current_web['SDWCH Loadcase.1']
        del rf_summary_current_web['SDWCH RF.1']
        del rf_summary_current_web['SDWCH Loadcase.1']
        
        rf_summary_only_rfs = rf_summary_current_web[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
        rf_summary_current_web['Critical RF'] = rf_summary_only_rfs.min(axis=1)
        rf_summary_current_mat = rf_summary_current_web.values

            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]               
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current_web.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:]

     
        #
        
        wb.save()
        app.quit()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")    
        
    elif failure_type == 'SDWCH_P':
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Sandwich RF Summary')
        
        # Wrinkling Top Facesheet
        wb.sheets['Sandwich RF Summary'].range('G2','H9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Wrinkling'] == "HIGH"].index)
        rf_table_sorted['RF Wrinkling'] = rf_table_sorted['RF Wrinkling'].astype(float)
        rf_table_sorted =  rf_table_sorted.sort_values('RF Wrinkling', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Wrinkling'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Wrinkling']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Wrinkling','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Wrinkling RF Top'] = rf_summary_current['RF Wrinkling']
        rf_summary_current['Wrinkling Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Wrinkling']
        del rf_summary_current['Subcase ID']
        
        # Wrinkling Bottom Facesheet
        wb.sheets['Sandwich RF Summary'].range('S2','T9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF Wrinkling.1'] == "HIGH"].index)
        rf_table_sorted['RF Wrinkling.1'] = rf_table_sorted['RF Wrinkling.1'].astype(float)
        rf_table_sorted =  rf_table_sorted.sort_values('RF Wrinkling.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF Wrinkling.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF Wrinkling.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF Wrinkling.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['Wrinkling RF Bottom'] = rf_summary_current['RF Wrinkling.1']
        rf_summary_current['Wrinkling Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF Wrinkling.1']
        del rf_summary_current['Subcase ID']
        
        # TRES-SDWCH Top
        wb.sheets['Sandwich RF Summary'].range('I2','J9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF DT'] == "HIGH"].index)
        rf_table_sorted['RF DT'] = rf_table_sorted['RF DT'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF DT', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF DT'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF DT']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF DT','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['TRES-SDWCH RF Top'] = rf_summary_current['RF DT'].astype(float)
        rf_summary_current['TRES-SDWCH Loadcase Top'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF DT']
        del rf_summary_current['Subcase ID']
        
        # TRES-SDWCH Bottom
        wb.sheets['Sandwich RF Summary'].range('I2','J9999').clear_contents()
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF DT.1'] == "HIGH"].index)
        rf_table_sorted['RF DT.1'] = rf_table_sorted['RF DT.1'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF DT.1', ascending=True)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF DT.1'].notna()]
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed[['Property ID','Subcase ID','RF DT.1']]
        
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF DT.1','Subcase ID']], how='left', on='Property ID')
        
        rf_summary_current['TRES-SDWCH RF Bottom'] = rf_summary_current['RF DT.1'].astype(float)
        rf_summary_current['TRES-SDWCH Loadcase Bottom'] = rf_summary_current['Subcase ID']
        
        del rf_summary_current['RF DT.1']
        del rf_summary_current['Subcase ID']
        
        
        
        # extreme
        wb.sheets['Sandwich RF Summary'].range('B2','F9999').clear_contents()
        rf_summary_only_rfs = rf_summary_current[['Wrinkling RF Top','Wrinkling RF Bottom','TRES-SDWCH RF Top','TRES-SDWCH RF Bottom',
                                                  'Intracell Buckling RF Top','Intracell Buckling RF Bottom',
                                                  'Shear Crimping RF Top','Shear Crimping RF Bottom','ILSS-SDWCH RF Top',
                                                  'ILSS-SDWCH RF Bottom','UNTCHD-SDWCH RF Top','UNTCHD-SDWCH RF Bottom',
                                                  'Unfolding RF','Core Shear RF','Core Crushing RF','Flatwise RF']]
        rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
        rf_summary_current_mat = rf_summary_current.values
        
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        rf_summary_current_regions = pd.DataFrame(columns=['regions'])
        failure_region_cross = pd.DataFrame([])
        
        failure_region_cross_dict = {'Wrinkling':'Facesheet','TRES-SDWCH':'Facesheet','Intracell Buckling':'Facesheet','Intracell Buckling':'Facesheet',
        'Shear Crimping':'Facesheet','Shear Crimping':'Facesheet','ILSS-SDWCH':'Facesheet',
        'ILSS-SDWCH':'Facesheet','UNTCHD-SDWCH':'Facesheet','UNTCHD-SDWCH':'Facesheet',
        'Unfolding':'Ramp','Core Shear':'Core','Core Crushing':'Core','Flatwise':'Core'}
        
        failure_region_cross = pd.concat([pd.DataFrame(failure_region_cross_dict.keys(),columns=['failure type']),pd.DataFrame(failure_region_cross_dict.values(),columns=['region'])],axis=1)
        
        
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+3].split(" RF")[0]],columns=['failure type'])],ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
            
        rf_summary_current_failures = rf_summary_current_failures.merge(failure_region_cross, how='left', on='failure type')
        
        wb.sheets['Sandwich RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Sandwich RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Sandwich RF Summary'].range('G2').value = rf_summary_current_mat[:,6:]
        wb.save()
        # Comm. with Web RF Summary
        sdwch_overall_rf_summary = pd.read_excel(common_input_file_location, sheet_name='Sandwich RF Summary')
        sdwch_overall_rf_summary = sdwch_overall_rf_summary[['Property ID','Critical RF','Critical Loadcase']]
        sdwch_overall_rf_summary['SDWCH RF.1'] = sdwch_overall_rf_summary['Critical RF']
        sdwch_overall_rf_summary['SDWCH Loadcase.1'] = sdwch_overall_rf_summary['Critical Loadcase']
        del sdwch_overall_rf_summary['Critical RF']
        del sdwch_overall_rf_summary['Critical Loadcase']
        
        rf_summary_current_web = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current_web = rf_summary_current_web.merge(sdwch_overall_rf_summary[[
            'Property ID','SDWCH RF.1','SDWCH Loadcase.1']], how='left', on='Property ID')
        
        rf_summary_current_web['SDWCH RF'] = rf_summary_current_web['SDWCH RF.1']
        rf_summary_current_web['SDWCH Loadcase'] = rf_summary_current_web['SDWCH Loadcase.1']
        del rf_summary_current_web['SDWCH RF.1']
        del rf_summary_current_web['SDWCH Loadcase.1']
        
        rf_summary_only_rfs = rf_summary_current_web[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
        rf_summary_current_web['Critical RF'] = rf_summary_only_rfs.min(axis=1)
        rf_summary_current_mat = rf_summary_current_web.values

            
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]               
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current_web.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)        
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:]
        
        
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
        # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")   
        
    elif failure_type == 'ILSS':        
        # if run_or_read_flag == 0:
        #     os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        # app = xw.App(visible=False)
        # wb = xw.Book(common_input_file_location)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "ERROR: Zero applied loads"].index)
        rf_table_sorted = rf_table.drop(rf_table[rf_table['RF'] == "RF HIGH"].index)
        rf_table_sorted = rf_table_sorted[rf_table_sorted['RF'].notna()]
        rf_table_sorted['RF']=rf_table_sorted['RF'].astype(float)
        rf_table_sorted = rf_table_sorted.sort_values('RF', ascending=True)
        rf_table_sorted_skimmed = rf_table_sorted.drop_duplicates(subset=['Property ID'],keep="first")
        rf_table_sorted_skimmed = rf_table_sorted_skimmed
        rf_table_sorted_skimmed = rf_table_sorted_skimmed.reset_index(drop=True)
        
        if sizing_flag == 0:
            wb.sheets['Web RF Summary'].range('V2','W9999').clear_contents()
            loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            rf_table_sorted_skimmed_loads = pd.concat([pd.DataFrame(np.full(shape=len(rf_table_sorted_skimmed),fill_value='ILSS')),rf_table_sorted_skimmed],axis=1,ignore_index=True)
            loads_summary_current_updated = pd.concat([loads_summary_current,rf_table_sorted_skimmed_loads],axis=0,ignore_index=True)
            loads_summary_current_updated.fillna("", inplace=True)
            loads_summary_current_updated = loads_summary_current_updated.reset_index(drop=True)
            loads_summary_current_updated_mat = loads_summary_current_updated.values
        
        rf_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
        rf_summary_current = rf_summary_current.drop_duplicates(subset=['Property ID'],keep="first")
        rf_summary_current = rf_summary_current.merge(rf_table_sorted_skimmed[[
            'Property ID','RF','Subcase ID','n1','n2','n3','n4']], how='left', on='Property ID')
        rf_summary_current['Panel Thickness'] = (rf_summary_current['n1'] + rf_summary_current['n2'] + rf_summary_current['n3'] + rf_summary_current['n4'])*0.184
        
        
        if sizing_flag == 0:
            rf_summary_current['ILSS RF'] = rf_summary_current['RF']
            rf_summary_current['ILSS Loadcase'] = rf_summary_current['Subcase ID']
            rf_summary_current['Thickness [mm]'].fillna(0, inplace=True)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if x['Panel Thickness'] >= x['Thickness [mm]']  else x['Thickness [mm]'], axis=1)
        elif sizing_flag == 1 or sizing_flag == 2:
            # rf_summary_current['Thickness [mm]'] = rf_summary_current['Panel Thickness']
            rf_summary_current['ILSS RF'] = rf_summary_current.apply(lambda x : x['RF'] if np.isnan(x['RF'])==False  else x['ILSS RF'], axis=1)
            rf_summary_current['Critical RF'] = rf_summary_current.apply(lambda x : x['ILSS RF'] if x['Critical Failure Mode']=='ILSS' else x['Critical RF'], axis=1)
            rf_summary_current['ILSS Loadcase'] = rf_summary_current.apply(lambda x : x['Subcase ID'] if pd.isnull(x['Subcase ID'])==False  else x['ILSS Loadcase'], axis=1)
            rf_summary_current['Thickness [mm]'] = rf_summary_current.apply(lambda x : x['Panel Thickness'] if np.isnan(x['Panel Thickness'])==False  else x['Thickness [mm]'], axis=1)
        
        
        
        del rf_summary_current['RF']
        del rf_summary_current['Subcase ID']
        del rf_summary_current['n1']
        del rf_summary_current['n2']
        del rf_summary_current['n3']
        del rf_summary_current['n4']
        del rf_summary_current['Panel Thickness']
        if sizing_flag == 0 or sizing_flag == 2:
            rf_summary_only_rfs = rf_summary_current[['MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current['Critical RF'] = rf_summary_only_rfs.min(axis=1)
            rf_summary_current_mat = rf_summary_current.values
        elif sizing_flag == 1:
            rf_summary_only_rfs = rf_summary_current[['Critical RF','MtrStr RF','StrCon RF','IrB2D RF','BuckOns RF','UNTCHD RF','ERES RF','TRES RF','COH RF','ILSS RF','SDWCH RF','DaDTS_W RF']]
            rf_summary_current_mat = rf_summary_current.values
        rf_summary_current_failures = pd.DataFrame(columns=['failure type'])
        
        for i in range(len(rf_summary_current_mat[:,0])):
            if pd.isnull(rf_summary_current_mat[i,2]) != True:
                j=np.where(rf_summary_current_mat[i,3:] == rf_summary_current_mat[i,2])
                rf_summary_current_mat[i,3] = rf_summary_current_mat[i,j[0][0]+4]
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([rf_summary_current.columns[j[0][0]+4].split(" ")[0]],columns=['failure type'])],ignore_index=True)   
            else:
                rf_summary_current_failures = pd.concat([rf_summary_current_failures,pd.DataFrame([np.nan],columns=['failure type'])],ignore_index=True)
                
               
        
        wb.sheets['Web RF Summary'].range('A2').value = rf_summary_current_mat[:,0:4]
        wb.sheets['Web RF Summary'].range('E2').value = rf_summary_current_failures.values
        wb.sheets['Web RF Summary'].range('F2').value = rf_summary_current_mat[:,5:27]
        if sizing_flag == 0:
            wb.sheets['WSF_analysis_detail'].range('A2').value = loads_summary_current_updated_mat[:,:]
        
        rf_table_sorted_top10 = rf_table_sorted.drop_duplicates(subset=['Property ID','Subcase ID'],keep="first")    
        rf_table_sorted_top10 = rf_table_sorted_top10.groupby('Property ID').head(10)
        rf_table_sorted_top10 = rf_table_sorted_top10.reset_index(drop=True)
        rf_det_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Detailed Summary')
        rf_det_summary_current = rf_det_summary_current.groupby('Property ID').head(10)
        rf_det_summary_current = rf_det_summary_current.reset_index(drop=True)
        rf_det_summary_current['g'] = rf_det_summary_current.groupby(['Property ID']).cumcount()
        rf_table_sorted_top10['g'] = rf_table_sorted_top10.groupby(['Property ID']).cumcount()
        rf_det_summary_current = rf_det_summary_current.merge(rf_table_sorted_top10[[
            'Property ID','RF','Subcase ID','g']], how='left', on=['Property ID','g'])
        # rf_det_summary_current = rf_det_summary_current.drop_duplicates(subset=['Property ID','Subcase ID','RF'],keep="first")
        rf_det_summary_current['ILSS RF'] = rf_det_summary_current['RF']
        rf_det_summary_current['ILSS Loadcase'] = rf_det_summary_current['Subcase ID']
        del rf_det_summary_current['RF']
        del rf_det_summary_current['Subcase ID']
        rf_det_summary_current_mat = rf_det_summary_current.values

        wb.sheets['Web RF Detailed Summary'].range('A2').value = rf_det_summary_current_mat[:,:-1]
        wb.save()
        # if run_or_read_flag == 0:
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        # app.quit()
    # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
        
        
        
        
#%% Methods 
def methods(loads,dimensions,allowables,failure_type,stage,ns1_ratio=None,ns2_ratio=None):
    if stage == 'sizing':
        if failure_type == 'MtrStr':
            
            Nx = loads[0]
            Ny = loads[1]
            Nxy = loads[2]
            Mx = loads[3]
            My = loads[4]
            Mxy = loads[5]
            
            t = dimensions[0]
            
            allow = allowables[0]
            S = 1 / 6 * t ** 2
            
            Sx1 = Nx / t + Mx / S
            Sy1 = Ny / t + My / S
            Sxy1 = Nxy / t + Mxy / S
            
            Sx2 = Nx / t - Mx / S
            Sy2 = Ny / t - My / S
            Sxy2 = Nxy / t - Mxy / S
            
            Svm1 = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            Svm2 = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5
            
            rf_vm_1 = allow / Svm1
            rf_vm_2 = allow / Svm2
            if pd.isnull(ns1_ratio) == False:   
                rf_Nsigma_1 = rf_vm_1 * ns1_ratio
                Svm_Nsigma_1 = Svm1 / ns1_ratio
            else:
                rf_Nsigma_1 = rf_vm_1
                Svm_Nsigma_1 = Svm1 
            if pd.isnull(ns2_ratio) == False:
                rf_Nsigma_2 = rf_vm_2 * ns2_ratio
                Svm_Nsigma_2 = Svm2 / ns2_ratio
            else: 
                rf_Nsigma_2 = rf_vm_2
                Svm_Nsigma_2 = Svm2 
            
            
            rf_critical = np.min([rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2])
            rf_array = [rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2,rf_critical,Svm1,Svm2,Svm_Nsigma_1,Svm_Nsigma_2]
            return rf_array
        elif failure_type == 'StrCon':
            
            Nx = loads['Nx']
            Ny = loads['Ny']
            Nxy = loads['Nxy']
            Mx = loads['Mx']
            My = loads['My']
            Mxy = loads['Mxy']
            
            t = dimensions['Panel Thickness (mm)']
            
            S = 1 / 6 * t ** 2

            df_stress = pd.DataFrame(columns=['Sx @Z1','Sy @Z1','Sxy @Z1','Sx @Z2','Sy @Z2','Sxy @Z2','S Von Mises @Z1','S Von Mises @Z2','S Max Principal @Z1','S Max Principal @Z2','S Min Principal @Z1','S Min Principal @Z2'])
            
            Sx1 = Nx / t + Mx / S
            df_stress['Sx @Z1'] = Sx1
            Sy1 = Ny / t + My / S
            df_stress['Sy @Z1'] = Sy1
            Sxy1 = Nxy / t + Mxy / S
            df_stress['Sxy @Z1'] = Sxy1
            
            Sx2 = Nx / t - Mx / S
            df_stress['Sx @Z2'] = Sx2
            Sy2 = Ny / t - My / S
            df_stress['Sy @Z2'] = Sy2
            Sxy2 = Nxy / t - Mxy / S
            df_stress['Sxy @Z2'] = Sxy2
            
            
            df_stress['S Von Mises @Z1'] = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            df_stress['S Von Mises @Z2'] = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5

            df_stress['S Max Principal @Z1'] = pd.concat([(Sx1 + Sy1) / 2 + (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5, (Sx1 + Sy1) / 2 - (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5],axis=1).max(axis=1)
            df_stress['S Max Principal @Z2'] = pd.concat([(Sx2 + Sy2) / 2 + (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5, (Sx2 + Sy2) / 2 - (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5],axis=1).max(axis=1)
            df_stress['S Min Principal @Z1'] = pd.concat([(Sx1 + Sy1) / 2 + (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5, (Sx1 + Sy1) / 2 - (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5],axis=1).min(axis=1)
            df_stress['S Min Principal @Z2'] = pd.concat([(Sx2 + Sy2) / 2 + (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5, (Sx2 + Sy2) / 2 - (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5],axis=1).min(axis=1)
            
            return df_stress
        elif failure_type == 'DaDTS_W':
            
            Nx = loads[0]
            Ny = loads[1]
            Nxy = loads[2]
            Mx = loads[3]
            My = loads[4]
            Mxy = loads[5]
            
            t = dimensions[0]
            
            allow = allowables[0]
            S = 1 / 6 * t ** 2
            
            Sx1 = Nx / t + Mx / S
            Sy1 = Ny / t + My / S
            Sxy1 = Nxy / t + Mxy / S
            
            Sx2 = Nx / t - Mx / S
            Sy2 = Ny / t - My / S
            Sxy2 = Nxy / t - Mxy / S
            
            Svm1 = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            Svm2 = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5
            
            rf_vm_1 = allow / Svm1
            rf_vm_2 = allow / Svm2
            if pd.isnull(ns1_ratio) == False:   
                rf_Nsigma_1 = rf_vm_1 * ns1_ratio
                Svm_Nsigma_1 = Svm1 / ns1_ratio
            else:
                rf_Nsigma_1 = rf_vm_1
                Svm_Nsigma_1 = Svm1 
            if pd.isnull(ns2_ratio) == False:
                rf_Nsigma_2 = rf_vm_2 * ns2_ratio
                Svm_Nsigma_2 = Svm2 / ns2_ratio
            else: 
                rf_Nsigma_2 = rf_vm_2
                Svm_Nsigma_2 = Svm2 
            
            
            rf_critical = np.min([rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2])
            rf_array = [rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2,rf_critical,Svm1,Svm2,Svm_Nsigma_1,Svm_Nsigma_2]
            return rf_array
        
        elif failure_type == 'BarStr':
            
            Fa = loads[0]
            Ma1 = loads[1]
            Ma2 = loads[2]
            Mb1 = loads[3]
            Mb2 = loads[4]
            Shear1 = loads[5]
            Shear2 = loads[6]
            Torque = loads[7]
            
            if dimensions[0] < dimensions[1]:
                t = dimensions[0]
                width = dimensions[1]
            else: 
                t = dimensions[1]
                width = dimensions[0]
            
            allow = allowables[0]
            
            I11 = t * width ** 3 / 12
            I22 = width * t ** 3 / 12
            
            SigmaAx = Fa / (t * width)
            
            SigmaB_M1A = Ma1 * width / (2 * I11)
            SigmaB_M2A = Ma2 * t / (2 * I22)
            SigmaB_M1B = Mb1 * width / (2 * I11)
            SigmaB_M2B = Mb2 * t / (2 * I22)
            
            SigmaC_A1 = SigmaAx + SigmaB_M1A + SigmaB_M2A
            SigmaC_A2 = SigmaAx - SigmaB_M1A + SigmaB_M2A
            SigmaC_A3 = SigmaAx + SigmaB_M1A - SigmaB_M2A
            SigmaC_A4 = SigmaAx - SigmaB_M1A - SigmaB_M2A
            
            SigmaC_B1 = SigmaAx + SigmaB_M1B + SigmaB_M2B
            SigmaC_B2 = SigmaAx - SigmaB_M1B + SigmaB_M2B
            SigmaC_B3 = SigmaAx + SigmaB_M1B - SigmaB_M2B
            SigmaC_B4 = SigmaAx - SigmaB_M1B - SigmaB_M2B
            
            
            SigmaM_Abs = np.max([np.abs(SigmaC_A1), np.abs(SigmaC_A2), np.abs(SigmaC_A3), np.abs(SigmaC_A4), np.abs(SigmaC_B1), np.abs(SigmaC_B2), np.abs(SigmaC_B3), np.abs(SigmaC_B4)])
            a = 1 / (3 + (1.8 / (width / t)))
            Tau_Torsion = Torque / (a * width * t ** 2)
            Tau_Max = ((Shear1 / (t * width)) ** 2 + (Shear2 / (t * width)) ** 2 + (Tau_Torsion) ** 2) ** 0.5
            
            Sigma_VM = (SigmaM_Abs ** 2 + 3 * Tau_Max ** 2) ** 0.5
            
            rf_vm = allow / Sigma_VM
            if pd.isnull(ns1_ratio) == False:
                rf_nsvm = rf_vm * ns1_ratio
                nsvm = Sigma_VM / ns1_ratio
            else:
                rf_nsvm = rf_vm
                nsvm = Sigma_VM
            rf_critical = np.min([rf_vm,rf_nsvm])
            rf_array = [rf_vm,rf_nsvm,rf_critical,Sigma_VM,nsvm]
            return rf_array
        elif failure_type == 'DaDTS_B':
            
            Fa = loads[0]
            Ma1 = loads[1]
            Ma2 = loads[2]
            Mb1 = loads[3]
            Mb2 = loads[4]
            Shear1 = loads[5]
            Shear2 = loads[6]
            Torque = loads[7]
            
            if dimensions[0] < dimensions[1]:
                t = dimensions[0]
                width = dimensions[1]
            else: 
                t = dimensions[1]
                width = dimensions[0]
            
            allow = allowables[0]
            
            I11 = t * width ** 3 / 12
            I22 = width * t ** 3 / 12
            
            SigmaAx = Fa / (t * width)
            
            SigmaB_M1A = Ma1 * width / (2 * I11)
            SigmaB_M2A = Ma2 * t / (2 * I22)
            SigmaB_M1B = Mb1 * width / (2 * I11)
            SigmaB_M2B = Mb2 * t / (2 * I22)
            
            SigmaC_A1 = SigmaAx + SigmaB_M1A + SigmaB_M2A
            SigmaC_A2 = SigmaAx - SigmaB_M1A + SigmaB_M2A
            SigmaC_A3 = SigmaAx + SigmaB_M1A - SigmaB_M2A
            SigmaC_A4 = SigmaAx - SigmaB_M1A - SigmaB_M2A
            
            SigmaC_B1 = SigmaAx + SigmaB_M1B + SigmaB_M2B
            SigmaC_B2 = SigmaAx - SigmaB_M1B + SigmaB_M2B
            SigmaC_B3 = SigmaAx + SigmaB_M1B - SigmaB_M2B
            SigmaC_B4 = SigmaAx - SigmaB_M1B - SigmaB_M2B
            
            
            SigmaM_Abs = np.max([np.abs(SigmaC_A1), np.abs(SigmaC_A2), np.abs(SigmaC_A3), np.abs(SigmaC_A4), np.abs(SigmaC_B1), np.abs(SigmaC_B2), np.abs(SigmaC_B3), np.abs(SigmaC_B4)])
            a = 1 / (3 + (1.8 / (width / t)))
            Tau_Torsion = Torque / (a * width * t ** 2)
            Tau_Max = ((Shear1 / (t * width)) ** 2 + (Shear2 / (t * width)) ** 2 + (Tau_Torsion) ** 2) ** 0.5
            
            Sigma_VM = (SigmaM_Abs ** 2 + 3 * Tau_Max ** 2) ** 0.5
            
            rf_vm = allow / Sigma_VM
            if pd.isnull(ns1_ratio) == False: 
                rf_nsvm = rf_vm * ns1_ratio
                nsvm = Sigma_VM / ns1_ratio
            else:
                rf_nsvm = rf_vm
                nsvm = Sigma_VM 
            rf_critical = np.min([rf_vm,rf_nsvm])
            rf_array = [rf_vm,rf_nsvm,rf_critical,Sigma_VM,nsvm]
            return rf_array
    elif stage == 'load import':
        if failure_type == 'StrCon':
            
            Nx = loads['Nx']
            Ny = loads['Ny']
            Nxy = loads['Nxy']
            Mx = loads['Mx']
            My = loads['My']
            Mxy = loads['Mxy']
            
            t = dimensions['Panel Thickness (mm)']
            
            S = 1 / 6 * t ** 2

            df_stress = pd.DataFrame(columns=['Sx @Z1','Sy @Z1','Sxy @Z1','Sx @Z2','Sy @Z2','Sxy @Z2','S Von Mises @Z1','S Von Mises @Z2','S Max Principal @Z1','S Max Principal @Z2','S Min Principal @Z1','S Min Principal @Z2'])
            
            Sx1 = Nx / t + Mx / S
            df_stress['Sx @Z1'] = Sx1
            Sy1 = Ny / t + My / S
            df_stress['Sy @Z1'] = Sy1
            Sxy1 = Nxy / t + Mxy / S
            df_stress['Sxy @Z1'] = Sxy1
            
            Sx2 = Nx / t - Mx / S
            df_stress['Sx @Z2'] = Sx2
            Sy2 = Ny / t - My / S
            df_stress['Sy @Z2'] = Sy2
            Sxy2 = Nxy / t - Mxy / S
            df_stress['Sxy @Z2'] = Sxy2
            
            
            df_stress['S Von Mises @Z1'] = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            df_stress['S Von Mises @Z2'] = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5

            df_stress['S Max Principal @Z1'] = pd.concat([(Sx1 + Sy1) / 2 + (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5, (Sx1 + Sy1) / 2 - (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5],axis=1).max(axis=1)
            df_stress['S Max Principal @Z2'] = pd.concat([(Sx2 + Sy2) / 2 + (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5, (Sx2 + Sy2) / 2 - (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5],axis=1).max(axis=1)
            df_stress['S Min Principal @Z1'] = pd.concat([(Sx1 + Sy1) / 2 + (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5, (Sx1 + Sy1) / 2 - (((Sx1 - Sy1) / 2) ** 2 + Sxy1 ** 2) ** 0.5],axis=1).min(axis=1)
            df_stress['S Min Principal @Z2'] = pd.concat([(Sx2 + Sy2) / 2 + (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5, (Sx2 + Sy2) / 2 - (((Sx2 - Sy2) / 2) ** 2 + Sxy2 ** 2) ** 0.5],axis=1).min(axis=1)
            
            # df_stress = pd.concat([Svm1,Svm2,Sp1Major,Sp2Major,Sp1Minor,Sp2Minor])

            return df_stress
        elif failure_type == 'MtrStr':
            if len(loads) != 1:
                df_stress = pd.DataFrame(columns=['Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'])
                Nx = loads['Nx Average']
                Ny = loads['Ny Average']
                Nxy = loads['Nxy Average']
                Mx = loads['Mx Average']
                My = loads['My Average']
                Mxy = loads['Mxy Average']
                
                t = dimensions['t [mm]']
                
                allow = allowables['Allowable']
            else:
                # ser_stress = pd.Series()
                Nx = loads['Nx Average'][0]
                Ny = loads['Ny Average'][0]
                Nxy = loads['Nxy Average'][0]
                Mx = loads['Mx Average'][0]
                My = loads['My Average'][0]
                Mxy = loads['Mxy Average'][0]
                
                t = dimensions['t [mm]'][0]
                
                allow = allowables['Allowable'][0]
                
                
            S = 1 / 6 * t ** 2
            
            Sx1 = Nx / t + Mx / S
            Sy1 = Ny / t + My / S
            Sxy1 = Nxy / t + Mxy / S
            
            Sx2 = Nx / t - Mx / S
            Sy2 = Ny / t - My / S
            Sxy2 = Nxy / t - Mxy / S
            
            Svm1 = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            Svm2 = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5
            
            rf_vm_1 = allow / Svm1
            rf_vm_2 = allow / Svm2
            
            # if pd.isnull(ns1_ratio) == False:   
            #     rf_Nsigma_1 = rf_vm_1 * ns1_ratio
            # else:
            #     rf_Nsigma_1 = rf_vm_1
            # if pd.isnull(ns2_ratio) == False:
            #     rf_Nsigma_2 = rf_vm_2 * ns2_ratio
            # else: 
            ns1_ratio.fillna(1)
            ns2_ratio.fillna(1)  
            Sns1 = Svm1 / ns1_ratio
            Sns2 = Svm2 / ns2_ratio
            rf_Nsigma_1 = rf_vm_1 * ns1_ratio
            rf_Nsigma_2 = rf_vm_2 * ns2_ratio
            if len(loads) != 1: 
                df_stress['Average Von Mises Z1'] = Svm1
                df_stress['Average Von Mises Z2'] = Svm2
                df_stress['N-Sigma Von Mises Z1'] = Sns1
                df_stress['N-Sigma Von Mises Z2'] = Sns2
                
                df_stress['RF Average Von Mises Z1'] = rf_vm_1
                df_stress['RF Average Von Mises Z2'] = rf_vm_2
                df_stress['RF N-Sigma Von Mises Z1'] = rf_Nsigma_1
                df_stress['RF N-Sigma Von Mises Z2'] = rf_Nsigma_2
                
                
                df_stress['RF_Most_Critical'] = pd.concat([rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2],axis=1).min(axis=1)
            else:
                rf_crit = np.min([rf_vm_1,rf_vm_2,float(rf_Nsigma_1),float(rf_Nsigma_2)])
                list_stress = [[Svm1,Svm2,Sns1,Sns2,rf_vm_1,rf_vm_2,float(rf_Nsigma_1),float(rf_Nsigma_2),rf_crit]]
                df_stress=pd.DataFrame(list_stress,columns=['Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'])
            return df_stress
        
        elif failure_type == 'DaDTS_W':
            
            if 'Panel Thickness (mm)' not in list(dimensions.columns):
                dimensions = dimensions.rename(columns={'t [mm]':'Panel Thickness (mm)'})
            if len(loads) != 1:
                df_stress = pd.DataFrame(columns=['Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'])
                Nx = loads['Nx Average']
                Ny = loads['Ny Average']
                Nxy = loads['Nxy Average']
                Mx = loads['Mx Average']
                My = loads['My Average']
                Mxy = loads['Mxy Average']
                
                t = dimensions['Panel Thickness (mm)']
                
                allow = allowables['Allowable']
            else:
                # ser_stress = pd.Series()
                Nx = loads['Nx Average'][0]
                Ny = loads['Ny Average'][0]
                Nxy = loads['Nxy Average'][0]
                Mx = loads['Mx Average'][0]
                My = loads['My Average'][0]
                Mxy = loads['Mxy Average'][0]
                
                t = dimensions['Panel Thickness (mm)'][0]
                
                allow = allowables['Allowable'][0]
                
                
            S = 1 / 6 * t ** 2
            
            Sx1 = Nx / t + Mx / S
            Sy1 = Ny / t + My / S
            Sxy1 = Nxy / t + Mxy / S
            
            Sx2 = Nx / t - Mx / S
            Sy2 = Ny / t - My / S
            Sxy2 = Nxy / t - Mxy / S
            
            Svm1 = (Sx1 ** 2 + Sy1 ** 2 - Sx1 * Sy1 + 3 * Sxy1 ** 2) ** 0.5
            Svm2 = (Sx2 ** 2 + Sy2 ** 2 - Sx2 * Sy2 + 3 * Sxy2 ** 2) ** 0.5
            
            rf_vm_1 = allow / Svm1
            rf_vm_2 = allow / Svm2
            
            # if pd.isnull(ns1_ratio) == False:   
            #     rf_Nsigma_1 = rf_vm_1 * ns1_ratio
            # else:
            #     rf_Nsigma_1 = rf_vm_1
            # if pd.isnull(ns2_ratio) == False:
            #     rf_Nsigma_2 = rf_vm_2 * ns2_ratio
            # else: 
            ns1_ratio.fillna(1)
            ns2_ratio.fillna(1)  
            Sns1 = Svm1 / ns1_ratio
            Sns2 = Svm2 / ns2_ratio
            rf_Nsigma_1 = rf_vm_1 * ns1_ratio
            rf_Nsigma_2 = rf_vm_2 * ns2_ratio
            if len(loads) != 1: 
                df_stress['Average Von Mises Z1'] = Svm1
                df_stress['Average Von Mises Z2'] = Svm2
                df_stress['N-Sigma Von Mises Z1'] = Sns1
                df_stress['N-Sigma Von Mises Z2'] = Sns2
                
                df_stress['RF Average Von Mises Z1'] = rf_vm_1
                df_stress['RF Average Von Mises Z2'] = rf_vm_2
                df_stress['RF N-Sigma Von Mises Z1'] = rf_Nsigma_1
                df_stress['RF N-Sigma Von Mises Z2'] = rf_Nsigma_2
                
                
                df_stress['RF_Most_Critical'] = pd.concat([rf_vm_1,rf_vm_2,rf_Nsigma_1,rf_Nsigma_2],axis=1).min(axis=1)
            else:
                rf_crit = np.min([rf_vm_1,rf_vm_2,float(rf_Nsigma_1),float(rf_Nsigma_2)])
                list_stress = [[Svm1,Svm2,Sns1,Sns2,rf_vm_1,rf_vm_2,float(rf_Nsigma_1),float(rf_Nsigma_2),rf_crit]]
                df_stress=pd.DataFrame(list_stress,columns=['Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'])
            return df_stress
            
        elif failure_type == 'BarStr':
            
            Fa = loads['Axial Force']
            Ma1 = loads['Bending Moment A1']
            Ma2 = loads['Bending Moment A2']
            Mb1 = loads['Bending Moment B1']
            Mb2 = loads['Bending Moment B2']
            Shear1 = loads['Shear Force 1']
            Shear2 = loads['Shear Force 2']
            Torque = loads['Torque']
            
            
            t = dimensions.min(axis=1)
            width = dimensions.max(axis=1)
            
            
            I11 = t * width ** 3 / 12
            I22 = width * t ** 3 / 12
            
            SigmaAx = Fa / (t * width)
            
            SigmaB_M1A = Ma1 * width / (2 * I11)
            SigmaB_M2A = Ma2 * t / (2 * I22)
            SigmaB_M1B = Mb1 * width / (2 * I11)
            SigmaB_M2B = Mb2 * t / (2 * I22)
            
            SigmaC_A1 = SigmaAx + SigmaB_M1A + SigmaB_M2A
            SigmaC_A2 = SigmaAx - SigmaB_M1A + SigmaB_M2A
            SigmaC_A3 = SigmaAx + SigmaB_M1A - SigmaB_M2A
            SigmaC_A4 = SigmaAx - SigmaB_M1A - SigmaB_M2A
            
            SigmaC_B1 = SigmaAx + SigmaB_M1B + SigmaB_M2B
            SigmaC_B2 = SigmaAx - SigmaB_M1B + SigmaB_M2B
            SigmaC_B3 = SigmaAx + SigmaB_M1B - SigmaB_M2B
            SigmaC_B4 = SigmaAx - SigmaB_M1B - SigmaB_M2B
            
            df_stress = pd.DataFrame(columns=['Max Absolute Axial Stress','Max Shear Stress','Von Mises Stress'])
            SigmaM_Abs = pd.concat([SigmaC_A1.abs(), SigmaC_A2.abs(), SigmaC_A3.abs(), SigmaC_A4.abs(), SigmaC_B1.abs(), SigmaC_B2.abs(), SigmaC_B3.abs(), SigmaC_B4.abs()],axis=1).max(axis=1)
            a = 1 / (3 + (1.8 / (width / t)))
            Tau_Torsion = Torque / (a * width * t ** 2)
            Tau_Max = ((Shear1 / (t * width)) ** 2 + (Shear2 / (t * width)) ** 2 + (Tau_Torsion) ** 2) ** 0.5
            
            Sigma_VM = (SigmaM_Abs ** 2 + 3 * Tau_Max ** 2) ** 0.5
            
            df_stress['Average Von Mises'] = Sigma_VM
            
            ns1_ratio.fillna(1)
            Sigma_NS = Sigma_VM * ns1_ratio

            df_stress['N-Sigma Von Mises'] = Sigma_NS
            
            
            return df_stress
        elif failure_type == 'DaDTS_B':
            
            Fa = loads['Axial Force']
            Ma1 = loads['Bending Moment A1']
            Ma2 = loads['Bending Moment A2']
            Mb1 = loads['Bending Moment B1']
            Mb2 = loads['Bending Moment B2']
            Shear1 = loads['Shear Force 1']
            Shear2 = loads['Shear Force 2']
            Torque = loads['Torque']
            
            
            t = dimensions.min(axis=1)
            width = dimensions.max(axis=1)
            
            
            I11 = t * width ** 3 / 12
            I22 = width * t ** 3 / 12
            
            SigmaAx = Fa / (t * width)
            
            SigmaB_M1A = Ma1 * width / (2 * I11)
            SigmaB_M2A = Ma2 * t / (2 * I22)
            SigmaB_M1B = Mb1 * width / (2 * I11)
            SigmaB_M2B = Mb2 * t / (2 * I22)
            
            SigmaC_A1 = SigmaAx + SigmaB_M1A + SigmaB_M2A
            SigmaC_A2 = SigmaAx - SigmaB_M1A + SigmaB_M2A
            SigmaC_A3 = SigmaAx + SigmaB_M1A - SigmaB_M2A
            SigmaC_A4 = SigmaAx - SigmaB_M1A - SigmaB_M2A
            
            SigmaC_B1 = SigmaAx + SigmaB_M1B + SigmaB_M2B
            SigmaC_B2 = SigmaAx - SigmaB_M1B + SigmaB_M2B
            SigmaC_B3 = SigmaAx + SigmaB_M1B - SigmaB_M2B
            SigmaC_B4 = SigmaAx - SigmaB_M1B - SigmaB_M2B
            
            df_stress = pd.DataFrame(columns=['Max Absolute Axial Stress','Max Shear Stress','Von Mises Stress'])
            SigmaM_Abs = pd.concat([SigmaC_A1.abs(), SigmaC_A2.abs(), SigmaC_A3.abs(), SigmaC_A4.abs(), SigmaC_B1.abs(), SigmaC_B2.abs(), SigmaC_B3.abs(), SigmaC_B4.abs()],axis=1).max(axis=1)
            a = 1 / (3 + (1.8 / (width / t)))
            Tau_Torsion = Torque / (a * width * t ** 2)
            Tau_Max = ((Shear1 / (t * width)) ** 2 + (Shear2 / (t * width)) ** 2 + (Tau_Torsion) ** 2) ** 0.5
            
            Sigma_VM = (SigmaM_Abs ** 2 + 3 * Tau_Max ** 2) ** 0.5
            
            df_stress['Average Von Mises'] = Sigma_VM
            
            
            ns1_ratio.fillna(1)
            Sigma_NS = Sigma_VM * ns1_ratio

            
            df_stress['N-Sigma Von Mises'] = Sigma_NS
            
            
            return df_stress
        
#%% detailed sizing setup    
def detailed_sizing_setup(common_input_file_location,stress_toolbox_path,output_dir,analysis_type_input,logfile,output_names_sizing,run_or_read_sizing):
    loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
    loads_summary_current_bar = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
    web_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
    bar_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
    
    #MtrStr
    try: 
        t_in = time.time()
        if run_or_read_sizing['MtrStr'] == 0:
            web_summary_current_MtrStr = web_summary_current[['Property ID','MtrStr RF','MtrStr Loadcase']]
            web_summary_current_MtrStr = web_summary_current_MtrStr.rename(columns={'MtrStr Loadcase':'Subcase ID'})
            web_summary_current_MtrStr = web_summary_current_MtrStr.dropna(axis=0, how='all')
            if len(web_summary_current_MtrStr['MtrStr RF']) > 0 and analysis_type_input['MtrStr'] == 2:
                print("detailed sizing for all properties for failure mode: MtrStr")
                web_summary_current_MtrStr['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_MtrStr = loads_summary_current[loads_summary_current[0] == 'MtrStr' ]
                loads_summary_current_MtrStr = loads_summary_current_MtrStr.dropna(axis=1, how='all')
                loads_summary_current_MtrStr.columns = ['Failure Type','Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','t [mm]','Material','Allowable','Temperature','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']
                loads_summary_current_MtrStr = loads_summary_current_MtrStr.merge(web_summary_current_MtrStr[[
                    'Property ID','Subcase ID','MtrStr RF','sizing_flag']], how='left', on= ['Property ID','Subcase ID'])
                loads_summary_current_MtrStr = loads_summary_current_MtrStr[loads_summary_current_MtrStr['sizing_flag'] == 2]
                loads_summary_current_MtrStr = loads_summary_current_MtrStr[['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','t [mm]','Material','Allowable','Temperature','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']]
                loads_summary_current_MtrStr.drop_duplicates(subset=['Property ID','Subcase ID'])
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_MtrStr,'MtrStr')
                rf_summary_table_backend(common_input_file_location,output_dir,'MtrStr',sized_rows)
        elif run_or_read_sizing['MtrStr'] == 1:
            print("reading sizing results for: MtrStr")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['MtrStr'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'MtrStr',rf_table)
        t_out = time.time()
        logfile.write('MtrStr time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in MtrStr Sizing \n')
        logfile.write(f'{e}\n')    
    # DaDTS_W
    try: 
        t_in = time.time()
        if run_or_read_sizing['DaDTS_W'] == 0:
            web_summary_current_DaDTS_W = web_summary_current[['Property ID','DaDTS_W RF','DaDTS_W Loadcase']]
            web_summary_current_DaDTS_W = web_summary_current_DaDTS_W.rename(columns={'DaDTS_W Loadcase':'Subcase ID'})
            web_summary_current_DaDTS_W = web_summary_current_DaDTS_W.dropna(axis=0, how='all')
            if len(web_summary_current_DaDTS_W) > 0 and analysis_type_input['DaDTS_W'] == 2:
                print("detailed sizing for all properties for failure mode: DaDTS_W")
                web_summary_current_DaDTS_W['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_DaDTS_W = loads_summary_current[loads_summary_current[0] == 'DaDTS_W' ]
                loads_summary_current_DaDTS_W=loads_summary_current_DaDTS_W.dropna(axis=1, how='all')
                loads_summary_current_DaDTS_W.columns = ['Failure Type','Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','Panel Thickness (mm)','Material','Allowable','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']
                loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W.merge(web_summary_current_DaDTS_W[[
                    'Property ID','Subcase ID','DaDTS_W RF','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W[loads_summary_current_DaDTS_W['sizing_flag'] == 2]
                loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W[['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','Panel Thickness (mm)','Material','Allowable','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']]
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_DaDTS_W,'DaDTS_W')
                rf_summary_table_backend(common_input_file_location,output_dir,'DaDTS_W',sized_rows)
        elif run_or_read_sizing['DaDTS_W'] == 1:
            print("reading sizing results for: DaDTS_W")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['DaDTS_W'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'DaDTS_W',rf_table)    
        t_out = time.time()
        logfile.write('DaDTS_W time elapsed:'+str(t_out-t_in)+"\n")        

    except Exception as e:
        logfile.write('ERROR in DaDTS_W Sizing \n')
        logfile.write(f'{e}\n')
    # BarStr : Bar Strength
    try:
        t_in = time.time()
        if run_or_read_sizing['BarStr'] == 0:    
            bar_summary_current_BarStr = bar_summary_current[['Property ID','BarStr RF','BarStr Loadcase']]
            bar_summary_current_BarStr = bar_summary_current_BarStr.rename(columns={'BarStr Loadcase':'Subcase ID'})
            bar_summary_current_BarStr = bar_summary_current_BarStr.dropna(axis=0, how='all')
            if len(bar_summary_current_BarStr) > 0 and analysis_type_input['BarStr'] == 2:
                print("detailed sizing for all properties for failure mode: BarStr")
                bar_summary_current_BarStr['sizing_flag'] = 2
                loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
                loads_summary_current_BarStr = loads_summary_current_bar[loads_summary_current_bar[0] == 'BarStr' ]
                loads_summary_current_BarStr=loads_summary_current_BarStr.dropna(axis=1, how='all')
                loads_summary_current_BarStr.columns = ['Failure Type','Subcase ID',
                'Property ID',
                'Material',
                'Allowable',
                'Temperature',
                'Bending Moment A1',
                'Bending Moment A2',
                'Bending Moment B1',
                'Bending Moment B2',
                'Shear Force 1',
                'Shear Force 2',
                'Axial Force',
                'Torque',
                'Dimension 1',
                'Dimension 2',
                'Area',
                'Average Von Mises',
                'N-Sigma Von Mises',
                'RF Average Von Mises',
                'RF N-Sigma Von Mises',
                'RF_Most_Critical']
                loads_summary_current_BarStr = loads_summary_current_BarStr.merge(bar_summary_current_BarStr[[
                    'Property ID','BarStr RF','Subcase ID','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_BarStr = loads_summary_current_BarStr[loads_summary_current_BarStr['sizing_flag'] == 2]
                loads_summary_current_BarStr = loads_summary_current_BarStr[['Subcase ID',
                'Property ID','Material','Allowable','Temperature','Bending Moment A1','Bending Moment A2',
                'Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Axial Force','Torque','Dimension 1',
                'Dimension 2','Area','Average Von Mises','N-Sigma Von Mises','RF Average Von Mises','RF N-Sigma Von Mises','RF_Most_Critical']]
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_BarStr,'BarStr')
                rf_summary_table_backend(common_input_file_location,output_dir,'BarStr',sized_rows)
        elif run_or_read_sizing['BarStr'] == 1:
            print("reading sizing results for: BarStr")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['BarStr'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'BarStr',rf_table)    
        t_out = time.time()
        logfile.write('BarStr time elapsed:'+str(t_out-t_in)+"\n")     
    except Exception as e:
        logfile.write('ERROR in BarStr Sizing \n')
        logfile.write(f'{e}\n')
    # DaDTS_B : Durability Screening Bar
    try:
        t_in = time.time()
        if run_or_read_sizing['DaDTS_B'] == 0:    
            bar_summary_current_DaDTS_B = bar_summary_current[['Property ID','DaDTS_B RF','DaDTS_B Loadcase']]
            bar_summary_current_DaDTS_B = bar_summary_current_DaDTS_B.rename(columns={'DaDTS_B Loadcase':'Subcase ID'})
            bar_summary_current_DaDTS_B = bar_summary_current_DaDTS_B.dropna(axis=0, how='all')
            if len(bar_summary_current_DaDTS_B) > 0 and analysis_type_input['DaDTS_B'] == 2:
                print("detailed sizing for all properties for failure mode: DaDTS_B")
                bar_summary_current_DaDTS_B['sizing_flag'] = 2
                loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
                loads_summary_current_DaDTS_B = loads_summary_current_bar[loads_summary_current_bar[0] == 'DaDTS_B' ]
                loads_summary_current_DaDTS_B=loads_summary_current_DaDTS_B.dropna(axis=1, how='all')
                loads_summary_current_DaDTS_B.columns = ['Failure Type',
                'Property ID','Subcase ID','Dimension 2','Dimension 1','Bending Moment A1','Bending Moment A2',
                'Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Axial Force',
                'Torque','Allowable','N-Sigma Von Mises','Average Von Mises','RF Average Von Mises',
                'RF N-Sigma Von Mises','RF_Most_Critical']
                loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B.merge(bar_summary_current_DaDTS_B[[
                    'Property ID','DaDTS_B RF','Subcase ID','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B[loads_summary_current_DaDTS_B['sizing_flag'] == 2]
                loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B[[
                'Property ID','Subcase ID','Dimension 2','Dimension 1','Bending Moment A1','Bending Moment A2',
                'Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Axial Force',
                'Torque','Allowable','N-Sigma Von Mises','Average Von Mises','RF Average Von Mises',
                'RF N-Sigma Von Mises','RF_Most_Critical']]
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_DaDTS_B,'DaDTS_B')
                rf_summary_table_backend(common_input_file_location,output_dir,'DaDTS_B',sized_rows)
        elif run_or_read_sizing['DaDTS_B'] == 1:
            print("reading sizing results for: DaDTS_B")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['DaDTS_B'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'DaDTS_B',rf_table)  
        t_out = time.time()
        logfile.write('DaDTS_B time elapsed:'+str(t_out-t_in)+"\n") 
    except Exception as e:
        logfile.write('ERROR in DaDTS_B Sizing \n')
        logfile.write(f'{e}\n')
        
    # StrCon : Stress Concentration
    # try:
    t_in = time.time()
    if run_or_read_sizing['StrCon'] == 0: 
        web_summary_current_StrCon = web_summary_current[['Property ID','StrCon RF','StrCon Loadcase']]
        web_summary_current_StrCon = web_summary_current_StrCon.rename(columns={'StrCon Loadcase':'Subcase ID'})
        web_summary_current_StrCon = web_summary_current_StrCon.dropna(axis=0, how='all')
        if len(web_summary_current_StrCon) > 0 and analysis_type_input['StrCon'] == 2:
            print("detailed sizing for all properties for failure mode: StrCon")
            web_summary_current_StrCon['sizing_flag'] = 2
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_StrCon = loads_summary_current[loads_summary_current[0] == 'StrCon' ]
            loads_summary_current_StrCon=loads_summary_current_StrCon.dropna(axis=1, how='all')
            loads_summary_current_StrCon.columns = ['Failure Type',
            'Element ID',
            'Subcase ID',
            'Property ID',
            'Sx',
            'Sy',
            'Sxy',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            't',
            'Length',
            'Width',
            'Hole Geometry',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Kt',
            'Peak Stress',
            'Material',
            'Allowable',
            'Temperature',
            'RF']
            loads_summary_current_StrCon = loads_summary_current_StrCon.merge(web_summary_current_StrCon[[
                'Property ID','Subcase ID',
                'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
            loads_summary_current_StrCon = loads_summary_current_StrCon[loads_summary_current_StrCon['sizing_flag'] == 2]
            loads_summary_current_StrCon = loads_summary_current_StrCon[[
            'Element ID',
            'Subcase ID',
            'Property ID',
            'Sx',
            'Sy',
            'Sxy',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            't',
            'Length',
            'Width',
            'Hole Geometry',
            'Dhole',
            'Dhole 2',
            'Hc / angle',
            'Kt',
            'Peak Stress',
            'Material',
            'Allowable',
            'Temperature',
            'RF']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_StrCon,'StrCon')
            rf_summary_table_backend(common_input_file_location,output_dir,'StrCon',sized_rows)
    elif run_or_read_sizing['StrCon'] == 1:
        print("reading sizing results for: StrCon")
        rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['StrCon'], sep=',')
        if len(rf_table) != 0:
            rf_summary_table_backend(common_input_file_location,output_dir,'StrCon',rf_table)   
    t_out = time.time()
    logfile.write('StrCon time elapsed:'+str(t_out-t_in)+"\n")
    # except Exception as e:
    #     logfile.write('ERROR in StrCon Sizing \n')
    #     logfile.write(f'{e}\n')
                
        
    # IrB2D : Interrivet Buckling for Shells
    try:
        t_in = time.time()
        if run_or_read_sizing['IrB2D'] == 0: 
            web_summary_current_IrB2D = web_summary_current[['Property ID','IrB2D RF','IrB2D Loadcase']]
            web_summary_current_IrB2D = web_summary_current_IrB2D.rename(columns={'IrB2D Loadcase':'Subcase ID'})
            web_summary_current_IrB2D = web_summary_current_IrB2D.dropna(axis=0, how='all')
            if len(web_summary_current_IrB2D) > 0 and analysis_type_input['IrB2D'] == 2:
                print("detailed sizing for all properties for failure mode: IrB2D")
                web_summary_current_IrB2D['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_IrB2D = loads_summary_current[loads_summary_current[0] == 'IrB2D' ]
                loads_summary_current_IrB2D=loads_summary_current_IrB2D.dropna(axis=1, how='all')
                loads_summary_current_IrB2D.columns = ['Failure Type',
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Applied Load [N/mm]',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']
                
                loads_summary_current_IrB2D['n1'] = loads_summary_current_IrB2D['n1'].astype(int)
                loads_summary_current_IrB2D['n2'] = loads_summary_current_IrB2D['n2'].astype(int)
                loads_summary_current_IrB2D['n3'] = loads_summary_current_IrB2D['n3'].astype(int)
                loads_summary_current_IrB2D['n4'] = loads_summary_current_IrB2D['n4'].astype(int)
                loads_summary_current_IrB2D = loads_summary_current_IrB2D.merge(web_summary_current_IrB2D[[
                    'Property ID','Subcase ID','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_IrB2D = loads_summary_current_IrB2D[loads_summary_current_IrB2D['sizing_flag'] == 2]
                loads_summary_current_IrB2D = loads_summary_current_IrB2D[['Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Applied Load [N/mm]',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_IrB2D,'IrB2D')
                rf_summary_table_backend(common_input_file_location,output_dir,'IrB2D',sized_rows)
        elif run_or_read_sizing['IrB2D'] == 1:
            print("reading sizing results for: IrB2D")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['IrB2D'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'IrB2D',rf_table)   
        t_out = time.time()
        logfile.write('IrB2D time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in IrB2D Sizing \n')
        logfile.write(f'{e}\n')
    # IrB1D : Interrivet Buckling for Bars
    try:
        t_in = time.time()
        if run_or_read_sizing['IrB1D'] == 0:
            bar_summary_current_IrB1D = bar_summary_current[['Property ID','IrB1D RF','IrB1D Loadcase']]
            bar_summary_current_IrB1D = bar_summary_current_IrB1D.rename(columns={'IrB1D Loadcase':'Subcase ID'})
            bar_summary_current_IrB1D = bar_summary_current_IrB1D.dropna(axis=0, how='all')
            if len(bar_summary_current_IrB1D) > 0 and analysis_type_input['IrB1D'] == 2:
                print("detailed sizing for all properties for failure mode: IrB1D")
                bar_summary_current_IrB1D['sizing_flag'] = 2
                loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
                loads_summary_current_IrB1D = loads_summary_current_bar[loads_summary_current_bar[0] == 'IrB1D' ]
                loads_summary_current_IrB1D=loads_summary_current_IrB1D.dropna(axis=1, how='all')
                loads_summary_current_IrB1D.columns = ['Failure Type','Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Nx',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']
                loads_summary_current_IrB1D = loads_summary_current_IrB1D.merge(bar_summary_current_IrB1D[[
                    'Property ID','Subcase ID','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_IrB1D = loads_summary_current_IrB1D[loads_summary_current_IrB1D['sizing_flag'] == 2]
                loads_summary_current_IrB1D = loads_summary_current_IrB1D[['Subcase ID',
                'Element ID',
                'Property ID',
                'Pin Specification',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Rivet pitch',
                'Strength Calculation',
                'Nx',
                'RF',
                'Cir, buckling coefficient',
                'Inter Rivet Buckling Allowable (MPa)',
                'B-Value Knock-Down Factor',
                'Plate Thickness']]
                loads_summary_current_IrB1D['n1'] = loads_summary_current_IrB1D['n1'].astype(int)
                loads_summary_current_IrB1D['n2'] = loads_summary_current_IrB1D['n2'].astype(int)
                loads_summary_current_IrB1D['n3'] = loads_summary_current_IrB1D['n3'].astype(int)
                loads_summary_current_IrB1D['n4'] = loads_summary_current_IrB1D['n4'].astype(int)
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_IrB1D,'IrB1D')
                rf_summary_table_backend(common_input_file_location,output_dir,'IrB1D',sized_rows)
        elif run_or_read_sizing['IrB1D'] == 1:
            print("reading sizing results for: IrB1D")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['IrB1D'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'IrB1D',rf_table)  
        t_out = time.time()
        logfile.write('IrB1D time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in IrB1D Sizing \n')
        logfile.write(f'{e}\n')    
    # Crpl : Crippling
    try:
        t_in = time.time()
        if run_or_read_sizing['Crpl'] == 0:
            bar_summary_current_Crpl = bar_summary_current[['Property ID','Crpl RF','Crpl Loadcase']]
            bar_summary_current_Crpl = bar_summary_current_Crpl.rename(columns={'Crpl Loadcase':'Subcase ID'})
            bar_summary_current_Crpl = bar_summary_current_Crpl.dropna(axis=0, how='all')
            if len(bar_summary_current_Crpl) > 0 and analysis_type_input['Crpl'] == 2:
                print("detailed sizing for all properties for failure mode: Crpl")
                bar_summary_current_Crpl['sizing_flag'] = 2
                loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
                loads_summary_current_Crpl = loads_summary_current_bar[loads_summary_current_bar[0] == 'Crpl' ]
                loads_summary_current_Crpl=loads_summary_current_Crpl.dropna(axis=1, how='all')
                loads_summary_current_Crpl.columns = ['Failure Type','Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'Section',
                'Type',
                'b1 (mm)',
                'b2 (mm)',
                'b3 (mm)',
                'b4 (mm)',
                'b5 (mm)',
                't1 (mm)',
                't2 (mm)',
                't3 (mm)',
                't4 (mm)',
                't5 (mm)',
                'R (mm)',
                'Allowable basis',
                'Axial Force',
                'RF',
                'Remarks',
                'Applied Stress',
                'Fcc',
                'Fcc1',
                'Fcc2',
                'Fcc3',
                'Fcc4',
                'Fcy']
                loads_summary_current_Crpl = loads_summary_current_Crpl.merge(bar_summary_current_Crpl[[
                    'Property ID','Subcase ID',
                    'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_Crpl = loads_summary_current_Crpl[loads_summary_current_Crpl['sizing_flag'] == 2]
                loads_summary_current_Crpl = loads_summary_current_Crpl[['Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'Section',
                'Type',
                'b1 (mm)',
                'b2 (mm)',
                'b3 (mm)',
                'b4 (mm)',
                'b5 (mm)',
                't1 (mm)',
                't2 (mm)',
                't3 (mm)',
                't4 (mm)',
                't5 (mm)',
                'R (mm)',
                'Allowable basis',
                'Axial Force',
                'RF',
                'Remarks',
                'Applied Stress',
                'Fcc',
                'Fcc1',
                'Fcc2',
                'Fcc3',
                'Fcc4',
                'Fcy']]
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_Crpl,'Crpl')
                rf_summary_table_backend(common_input_file_location,output_dir,'Crpl',sized_rows)
        elif run_or_read_sizing['Crpl'] == 1:
            print("reading sizing results for: Crpl")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['Crpl'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'Crpl',rf_table)  
        t_out = time.time()
        logfile.write('Crpl time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in Crpl Sizing \n')
        logfile.write(f'{e}\n')
    # LocBuck : Local Buckling
    # try:
    t_in = time.time()
    if run_or_read_sizing['LocBuck'] == 0:
        bar_summary_current_LocBuck = bar_summary_current[['Property ID','LocBuck RF','LocBuck Loadcase']]
        bar_summary_current_LocBuck = bar_summary_current_LocBuck.rename(columns={'LocBuck Loadcase':'Subcase ID'})
        bar_summary_current_LocBuck = bar_summary_current_LocBuck.dropna(axis=0, how='all')
        if len(bar_summary_current_LocBuck) > 0 and analysis_type_input['LocBuck'] == 2:
            print("detailed sizing for all properties for failure mode: LocBuck")
            bar_summary_current_LocBuck['sizing_flag'] = 2
            loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
            loads_summary_current_LocBuck = loads_summary_current_bar[loads_summary_current_bar[0] == 'LocBuck' ]
            loads_summary_current_LocBuck = loads_summary_current_LocBuck.dropna(axis=1, how='all')
            loads_summary_current_LocBuck
            loads_summary_current_LocBuck['n1.1']=4
            loads_summary_current_LocBuck['n1.2']=4
            loads_summary_current_LocBuck['n1.3']=4
            loads_summary_current_LocBuck['n1.4']=4
            loads_summary_current_LocBuck.columns = ['Failure Type','Subcase ID',
            'Property ID',
            'Unloaded edges',
            'Loaded Edge',
            'a(mm)',
            'b(mm)',
            'Nx, flange (N/mm)',
            'Nx, web (N/mm)',
            'Transverse Shear Effect',
            'Stiffener Type',
            'Web Height',
            'Material',
            'Material 2',
            'n1',
            'n2',
            'n3',
            'n4',
            'Axial Load on Section',
            'RF',
            'Nx,critical (One edge free one edge SS)',
            'Nx,critical (Elastically Clamped)',
            'Nx,critical (Simply Supported)',
            'Cbv',
            'Remarks',
            'Nx,critical (Simply Supported) 2',
            'σxcritical (One edge free one edge SS)',
            'σxcritical (Elastically Clamped)',
            'σxcritical (Simply Supported)',
            'n1.1',
            'n1.2',
            'n1.3',
            'n1.4']
            loads_summary_current_LocBuck['n1'] = loads_summary_current_LocBuck['n1'].astype(int)
            loads_summary_current_LocBuck['n2'] = loads_summary_current_LocBuck['n2'].astype(int)
            loads_summary_current_LocBuck['n3'] = loads_summary_current_LocBuck['n3'].astype(int)
            loads_summary_current_LocBuck['n4'] = loads_summary_current_LocBuck['n4'].astype(int)
            loads_summary_current_LocBuck = loads_summary_current_LocBuck.merge(bar_summary_current_LocBuck[[
                'Property ID','Subcase ID',
                'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
            loads_summary_current_LocBuck = loads_summary_current_LocBuck[loads_summary_current_LocBuck['sizing_flag'] == 2]
            loads_summary_current_LocBuck = loads_summary_current_LocBuck[['Subcase ID',
            'Property ID',
            'Unloaded edges',
            'Loaded Edge',
            'a(mm)',
            'b(mm)',
            'Nx, flange (N/mm)',
            'Nx, web (N/mm)',
            'Transverse Shear Effect',
            'Stiffener Type',
            'Web Height',
            'Material',
            'Material 2',
            'n1',
            'n2',
            'n3',
            'n4',
            'n1.1',
            'n1.2',
            'n1.3',
            'n1.4',
            'Axial Load on Section',
            'RF',
            'Nx,critical (One edge free one edge SS)',
            'Nx,critical (Elastically Clamped)',
            'Nx,critical (Simply Supported)',
            'Cbv',
            'Remarks',
            'Nx,critical (Simply Supported) 2',
            'σxcritical (One edge free one edge SS)',
            'σxcritical (Elastically Clamped)',
            'σxcritical (Simply Supported)']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_LocBuck,'LocBuck')
            rf_summary_table_backend(common_input_file_location,output_dir,'LocBuck',sized_rows)
    elif run_or_read_sizing['LocBuck'] == 1:
        print("reading sizing results for: LocBuck")
        rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['LocBuck'], sep=',')
        if len(rf_table) != 0:
            rf_summary_table_backend(common_input_file_location,output_dir,'LocBuck',rf_table)  
    t_out = time.time()
    logfile.write('LocBuck time elapsed:'+str(t_out-t_in)+"\n")
    # except Exception as e:
    #     logfile.write('ERROR in LocBuck Sizing \n')
    #     logfile.write(f'{e}\n')        
        
    # UNTCHD : Composite Unnotched Strength
    try:
        t_in = time.time()
        if run_or_read_sizing['UNTCHD'] == 0:
            web_summary_current_UNTCHD = web_summary_current[['Property ID','UNTCHD RF','UNTCHD Loadcase']]
            web_summary_current_UNTCHD = web_summary_current_UNTCHD.rename(columns={'UNTCHD Loadcase':'Subcase ID'})
            web_summary_current_UNTCHD = web_summary_current_UNTCHD.dropna(axis=0, how='all')
            if len(web_summary_current_UNTCHD) > 0 and analysis_type_input['UNTCHD'] == 2:
                print("detailed sizing for all properties for failure mode: UNTCHD")
                web_summary_current_UNTCHD['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_UNTCHD = loads_summary_current[loads_summary_current[0] == 'UNTCHD' ]
                loads_summary_current_UNTCHD=loads_summary_current_UNTCHD.dropna(axis=1, how='all')
                loads_summary_current_UNTCHD.columns = ['Failure Type',
                'Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'RF',
                'Failure Type2',
                'Cen',
                'Cbv']
                loads_summary_current_UNTCHD = loads_summary_current_UNTCHD.merge(web_summary_current_UNTCHD[[
                    'Property ID','Subcase ID',
                    'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_UNTCHD = loads_summary_current_UNTCHD[loads_summary_current_UNTCHD['sizing_flag'] == 2]
                loads_summary_current_UNTCHD = loads_summary_current_UNTCHD[['Subcase ID',
                'Element ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Nx',
                'Ny',
                'Nxy',
                'Mx',
                'My',
                'Mxy',
                'RF',
                'Failure Type2',
                'Cen',
                'Cbv']]
                loads_summary_current_UNTCHD['n1'] = loads_summary_current_UNTCHD['n1'].astype(int)
                loads_summary_current_UNTCHD['n2'] = loads_summary_current_UNTCHD['n2'].astype(int)
                loads_summary_current_UNTCHD['n3'] = loads_summary_current_UNTCHD['n3'].astype(int)
                loads_summary_current_UNTCHD['n4'] = loads_summary_current_UNTCHD['n4'].astype(int)
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_UNTCHD,'UNTCHD')
                rf_summary_table_backend(common_input_file_location,output_dir,'UNTCHD',sized_rows)
        elif run_or_read_sizing['UNTCHD'] == 1:
            print("reading sizing results for: UNTCHD")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['UNTCHD'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'UNTCHD',rf_table) 
        t_out = time.time()
        logfile.write('UNTCHD time elapsed:'+str(t_out-t_in)+"\n") 
    except Exception as e:
        logfile.write('ERROR in UNTCHD Sizing \n')
        logfile.write(f'{e}\n')
    # ERES : Edge Residual Strength
    try:
        t_in = time.time()
        if run_or_read_sizing['ERES'] == 0:
            web_summary_current_ERES = web_summary_current[['Property ID','ERES RF','ERES Loadcase']]
            web_summary_current_ERES = web_summary_current_ERES.rename(columns={'ERES Loadcase':'Subcase ID'})
            web_summary_current_ERES = web_summary_current_ERES.dropna(axis=0, how='all')
            if len(web_summary_current_ERES) > 0 and analysis_type_input['ERES'] == 2:
                print("detailed sizing for all properties for failure mode: ERES")
                web_summary_current_ERES['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_ERES = loads_summary_current[loads_summary_current[0] == 'ERES' ]
                loads_summary_current_ERES=loads_summary_current_ERES.dropna(axis=1, how='all')
                loads_summary_current_ERES.columns = ['Failure Type',
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Curvature',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'RF',
                'Critical Direction',
                'Compression Strain Allowable',
                'Tension Strain Allowable',
                'Cthickness',
                'Clayup',
                'Ccurvature',
                'Cdetectability',
                'Cen',
                'Cbv',
                'Applied Strain exx',
                'Applied Strain eyy',
                'Applied Strain gxy']
                loads_summary_current_ERES = loads_summary_current_ERES.merge(web_summary_current_ERES[[
                    'Property ID','Subcase ID',
                    'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_ERES = loads_summary_current_ERES[loads_summary_current_ERES['sizing_flag'] == 2]
                loads_summary_current_ERES = loads_summary_current_ERES[['Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Curvature',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'RF',
                'Critical Direction',
                'Compression Strain Allowable',
                'Tension Strain Allowable',
                'Cthickness',
                'Clayup',
                'Ccurvature',
                'Cdetectability',
                'Cen',
                'Cbv',
                'Applied Strain exx',
                'Applied Strain eyy',
                'Applied Strain gxy']]
                loads_summary_current_ERES['n1'] = loads_summary_current_ERES['n1'].astype(int)
                loads_summary_current_ERES['n2'] = loads_summary_current_ERES['n2'].astype(int)
                loads_summary_current_ERES['n3'] = loads_summary_current_ERES['n3'].astype(int)
                loads_summary_current_ERES['n4'] = loads_summary_current_ERES['n4'].astype(int)
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_ERES,'ERES')
                rf_summary_table_backend(common_input_file_location,output_dir,'ERES',sized_rows)
        elif run_or_read_sizing['ERES'] == 1:
            print("reading sizing results for: ERES")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['ERES'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'ERES',rf_table) 
        t_out = time.time()
        logfile.write('ERES time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in ERES Sizing \n')
        logfile.write(f'{e}\n')
    # TRES : Transverse Residual Strength
    try:
        t_in = time.time()
        if run_or_read_sizing['TRES'] == 0:
            web_summary_current_TRES = web_summary_current[['Property ID','TRES RF','TRES Loadcase']]
            web_summary_current_TRES = web_summary_current_TRES.rename(columns={'TRES Loadcase':'Subcase ID'})
            web_summary_current_TRES = web_summary_current_TRES.dropna(axis=0, how='all')
            if len(web_summary_current_TRES) > 0 and analysis_type_input['TRES'] == 2:
                print("detailed sizing for all properties for failure mode: TRES")
                web_summary_current_TRES['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_TRES = loads_summary_current[loads_summary_current[0] == 'TRES' ]
                loads_summary_current_TRES=loads_summary_current_TRES.dropna(axis=1, how='all')
                loads_summary_current_TRES.columns = ['Failure Type',
                'Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Elastic Modulus',
                'Panel Width (mm)',
                'Stiffener Flange Width (mm)',
                'Impactor Diameter (mm)',
                'Impactor Material',
                'Impact Energy (J)',
                'Cut-off Dent Depth (mm)',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'RF',
                'Failure Direction',
                'Applied exx',
                'Applied eyy',
                'Applied gxy']
                loads_summary_current_TRES = loads_summary_current_TRES.merge(web_summary_current_TRES[[
                    'Property ID','Subcase ID',
                    'sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_TRES = loads_summary_current_TRES[loads_summary_current_TRES['sizing_flag'] == 2]
                loads_summary_current_TRES = loads_summary_current_TRES[['Subcase ID',
                'Property ID',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'ply_angle1',
                'ply_angle2',
                'ply_angle3',
                'ply_angle4',
                'aoff',
                'Temperature',
                'Environment',
                'Elastic Modulus',
                'Panel Width (mm)',
                'Stiffener Flange Width (mm)',
                'Impactor Diameter (mm)',
                'Impactor Material',
                'Impact Energy (J)',
                'Cut-off Dent Depth (mm)',
                'Nx Average',
                'Ny Average',
                'Nxy Average',
                'Mx Average',
                'My Average',
                'Mxy Average',
                'RF',
                'Failure Direction',
                'Applied exx',
                'Applied eyy',
                'Applied gxy']]
                loads_summary_current_TRES['n1'] = loads_summary_current_TRES['n1'].astype(int)
                loads_summary_current_TRES['n2'] = loads_summary_current_TRES['n2'].astype(int)
                loads_summary_current_TRES['n3'] = loads_summary_current_TRES['n3'].astype(int)
                loads_summary_current_TRES['n4'] = loads_summary_current_TRES['n4'].astype(int)
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_TRES,'TRES')
                rf_summary_table_backend(common_input_file_location,output_dir,'TRES',sized_rows)
        elif run_or_read_sizing['TRES'] == 1:
            print("reading sizing results for: TRES")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['TRES'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'TRES',rf_table) 
        t_out = time.time()
        logfile.write('TRES time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in TRES Sizing \n')
        logfile.write(f'{e}\n')        
    # # ILSS : Interlaminar Shear Strength
    # try: 
    #     web_summary_current_ILSS = web_summary_current[web_summary_current["Critical Failure Mode"] == 'ILSS' ]
    #     if len(web_summary_current_ILSS) > 0 and analysis_type_input['ILSS'] == 1:
    #         web_summary_current_ILSS['sizing_flag'] = 1
    #         loads_summary_current=pd.DataFrame(loads_summary_current.values)
    #         loads_summary_current_ILSS = loads_summary_current[loads_summary_current[0] == 'ILSS' ]
    #         loads_summary_current_ILSS=loads_summary_current_TRES.dropna(axis=1, how='all')
    #         loads_summary_current_ILSS.columns = ['Failure Type',
    #         'Element ID',
    #         'Property ID',
    #         'Subcase ID',
    #         'Tx',
    #         'Ty',
    #         'Temperature',
    #         'Environment',
    #         'n1',
    #         'n2',
    #         'n3',
    #         'n4',
    #         'Material',
    #         'Full Environment',
    #         'RF',
    #         'Critical Ply Number',
    #         'Critical Ply Direction',
    #         'Tau_xz',
    #         'Tau_yz',
    #         'Tau_13',
    #         'Tau_23']
    #         loads_summary_current_ILSS = loads_summary_current_ILSS.merge(web_summary_current_ILSS[[
    #             'Property ID',
    #             'sizing_flag']], how='left', on='Property ID')
    #         loads_summary_current_ILSS = loads_summary_current_ILSS[loads_summary_current_ILSS['sizing_flag'] == 1]
    #         loads_summary_current_ILSS = loads_summary_current_ILSS[['Element ID',
    #         'Property ID',
    #         'Subcase ID',
    #         'Tx',
    #         'Ty',
    #         'Temperature',
    #         'Environment',
    #         'n1',
    #         'n2',
    #         'n3',
    #         'n4',
    #         'Material',
    #         'Full Environment',
    #         'RF',
    #         'Critical Ply Number',
    #         'Critical Ply Direction',
    #         'Tau_xz',
    #         'Tau_yz',
    #         'Tau_13',
    #         'Tau_23']]
    #         sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_ILSS,'ILSS')
    #         rf_summary_table(common_input_file_location,output_dir,'ILSS',sized_rows,1)
    # except Exception as e:
    #     logfile.write('ERROR in ILSS Sizing \n')
    #     logfile.write(f'{e}\n')        
    # # BuckOns : Buckling Onset (Ritz)
    try:
        t_in = time.time()
        if run_or_read_sizing['BuckOns'] == 0:
            web_summary_current_BuckOns = web_summary_current[['Property ID','BuckOns RF','BuckOns Loadcase']]
            web_summary_current_BuckOns = web_summary_current_BuckOns.rename(columns={'BuckOns Loadcase':'Subcase ID'})
            web_summary_current_BuckOns = web_summary_current_BuckOns.dropna(axis=0, how='all')
            if len(web_summary_current_BuckOns) > 0 and analysis_type_input['BuckOns'] == 2:
                print("detailed sizing for all properties for failure mode: BuckOns")
                web_summary_current_BuckOns['sizing_flag'] = 2
                loads_summary_current=pd.DataFrame(loads_summary_current.values)
                loads_summary_current_BuckOns = loads_summary_current[loads_summary_current[0] == 'BuckOns' ]
                loads_summary_current_BuckOns=loads_summary_current_BuckOns.dropna(axis=1, how='all')
                loads_summary_current_BuckOns.columns = ['Failure Type',
                'Subcase ID',
                'Property ID',
                'X Boundary Condition',
                'Y Boundary Condition',
                'Edge Restraint Definition',
                'Rotational Edge Fixity X (N/mm)',
                'Rotational Edge Fixity Y (N/mm)',
                'X Stiffener Material',
                'X Stiffener Type',
                'X Flange Definition for Restrained Condition',
                'X Flange Width (mm)',
                'n1 fx (ply1)',
                'n2 fx (ply2)',
                'n3 fx (ply3)',
                'n4 fx (ply4)',
                'X Web Width (mm)',
                'n1 wx (ply1)',
                'n2 wx (ply2)',
                'n3 wx (ply3)',
                'n4 wx (ply4)',
                'Y Stiffener Material',
                'Y Stiffener Type',
                'Y Flange Definition for Restrained Condition',
                'Y Flange Width (mm)',
                'n1 fy (ply1)',
                'n2 fy (ply2)',
                'n3 fy (ply3)',
                'n4 fy (ply4)',
                'Y Web Width (mm)',
                'n1 wy (ply1)',
                'n2 wy (ply2)',
                'n3 wy (ply3)',
                'n4 wy (ply4)',
                'Percent Fixity',
                'a (mm)',
                'b (mm)',
                'Rx (mm)',
                'Ry (mm)',  
                'Load Case Name',
                'NxU',
                'NxL',
                'NyU',
                'NyL',
                'Nxy',
                'Dhole (mm)',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'aoff',
                'RF',
                'NxU Critical (N/mm)',
                'NyU Critical (N/mm)',
                'Nxy Critical (N/mm)',
                'Hole Reduction Factor']
                loads_summary_current_BuckOns = loads_summary_current_BuckOns.merge(web_summary_current_BuckOns[[
                    'Property ID','Subcase ID','sizing_flag']], how='left', on=['Property ID','Subcase ID'])
                loads_summary_current_BuckOns = loads_summary_current_BuckOns[loads_summary_current_BuckOns['sizing_flag'] == 2]
                loads_summary_current_BuckOns = loads_summary_current_BuckOns[['Subcase ID',
                'Property ID',
                'X Boundary Condition',
                'Y Boundary Condition',
                'Edge Restraint Definition',
                'Rotational Edge Fixity X (N/mm)',
                'Rotational Edge Fixity Y (N/mm)',
                'X Stiffener Material',
                'X Stiffener Type',
                'X Flange Definition for Restrained Condition',
                'X Flange Width (mm)',
                'n1 fx (ply1)',
                'n2 fx (ply2)',
                'n3 fx (ply3)',
                'n4 fx (ply4)',
                'X Web Width (mm)',
                'n1 wx (ply1)',
                'n2 wx (ply2)',
                'n3 wx (ply3)',
                'n4 wx (ply4)',
                'Y Stiffener Material',
                'Y Stiffener Type',
                'Y Flange Definition for Restrained Condition',
                'Y Flange Width (mm)',
                'n1 fy (ply1)',
                'n2 fy (ply2)',
                'n3 fy (ply3)',
                'n4 fy (ply4)',
                'Y Web Width (mm)',
                'n1 wy (ply1)',
                'n2 wy (ply2)',
                'n3 wy (ply3)',
                'n4 wy (ply4)',
                'Percent Fixity',
                'a (mm)',
                'b (mm)',
                'Rx (mm)',
                'Ry (mm)',  
                'Load Case Name',
                'NxU',
                'NxL',
                'NyU',
                'NyL',
                'Nxy',
                'Dhole (mm)',
                'Material',
                'n1',
                'n2',
                'n3',
                'n4',
                'aoff',
                'RF',
                'NxU Critical (N/mm)',
                'NyU Critical (N/mm)',
                'Nxy Critical (N/mm)',
                'Hole Reduction Factor']]
                loads_summary_current_BuckOns['n1'] = loads_summary_current_BuckOns['n1'].astype(int)
                loads_summary_current_BuckOns['n2'] = loads_summary_current_BuckOns['n2'].astype(int)
                loads_summary_current_BuckOns['n3'] = loads_summary_current_BuckOns['n3'].astype(int)
                loads_summary_current_BuckOns['n4'] = loads_summary_current_BuckOns['n4'].astype(int)
                sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_BuckOns,'BuckOns')
                rf_summary_table_backend(common_input_file_location,output_dir,'BuckOns',sized_rows)    
        elif run_or_read_sizing['BuckOns'] == 1:
            print("reading sizing results for: BuckOns")
            rf_table = pd.read_csv(output_dir+'\\'+output_names_sizing['BuckOns'], sep=',')
            if len(rf_table) != 0:
                rf_summary_table_backend(common_input_file_location,output_dir,'BuckOns',rf_table) 
        t_out = time.time()
        logfile.write('BuckOns time elapsed:'+str(t_out-t_in)+"\n")
    except Exception as e:
        logfile.write('ERROR in BuckOns Sizing \n')
        logfile.write(f'{e}\n')        

#%% Sizer Setup
def sizer_setup(common_input_file_location,stress_toolbox_path,output_dir,analysis_type_input,logfile,output_names_sizing,run_or_read_sizing):
    loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
    loads_summary_current_bar = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
    web_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
    bar_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
    
    # MtrStr
    try: 
        web_summary_current_MtrStr = web_summary_current[web_summary_current["Critical Failure Mode"] == 'MtrStr' ]
        if len(web_summary_current_MtrStr) > 0 and analysis_type_input['MtrStr'] == 1:
            print("rapid sizing for properties with critical failure mode: MtrStr")
            web_summary_current_MtrStr['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_MtrStr = loads_summary_current[loads_summary_current[0] == 'MtrStr' ]
            loads_summary_current_MtrStr=loads_summary_current_MtrStr.dropna(axis=1, how='all')
            loads_summary_current_MtrStr.columns = ['Failure Type','Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','t [mm]','Material','Allowable','Temperature','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']
            loads_summary_current_MtrStr = loads_summary_current_MtrStr.merge(web_summary_current_MtrStr[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_MtrStr = loads_summary_current_MtrStr[loads_summary_current_MtrStr['sizing_flag'] == 1]
            loads_summary_current_MtrStr = loads_summary_current_MtrStr[['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','t [mm]','Material','Allowable','Temperature','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_MtrStr,'MtrStr')
            rf_summary_table(common_input_file_location,output_dir,'MtrStr',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in MtrStr Sizing \n')
        logfile.write(f'{e}\n')
    # DaDTS_W
    try: 
        web_summary_current_DaDTS_W = web_summary_current[web_summary_current["Critical Failure Mode"] == 'DaDTS_W' ]
        if len(web_summary_current_DaDTS_W) > 0 and analysis_type_input['DaDTS_W'] == 1:
            print("rapid sizing for properties with critical failure mode: DaDTS_W")
            web_summary_current_DaDTS_W['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_DaDTS_W = loads_summary_current[loads_summary_current[0] == 'DaDTS_W' ]
            loads_summary_current_DaDTS_W=loads_summary_current_DaDTS_W.dropna(axis=1, how='all')
            
            loads_summary_current_DaDTS_W.columns = ['Failure Type','Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','Panel Thickness (mm)','Material','Allowable','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']
            loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W.merge(web_summary_current_DaDTS_W[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W[loads_summary_current_DaDTS_W['sizing_flag'] == 1]
            loads_summary_current_DaDTS_W = loads_summary_current_DaDTS_W[['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','Panel Thickness (mm)','Material','Allowable','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_DaDTS_W,'DaDTS_W')
            rf_summary_table(common_input_file_location,output_dir,'DaDTS_W',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in DaDTS_W Sizing \n')
        logfile.write(f'{e}\n')
    # BarStr : Bar Strength
    # try:
    bar_summary_current_BarStr = bar_summary_current[bar_summary_current["Critical Failure Mode"] == 'BarStr' ]
    if len(bar_summary_current_BarStr) > 0 and analysis_type_input['BarStr'] == 1:
        print("rapid sizing for properties with critical failure mode: BarStr")
        bar_summary_current_BarStr['sizing_flag'] = 1
        loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
        loads_summary_current_BarStr = loads_summary_current_bar[loads_summary_current_bar[0] == 'BarStr' ]
        loads_summary_current_BarStr=loads_summary_current_BarStr.dropna(axis=1, how='all')
        loads_summary_current_BarStr.columns = ['Failure Type','Subcase ID',
        'Property ID',
        'Material',
        'Allowable',
        'Temperature',
        'Bending Moment A1',
        'Bending Moment A2',
        'Bending Moment B1',
        'Bending Moment B2',
        'Shear Force 1',
        'Shear Force 2',
        'Axial Force',
        'Torque',
        'Dimension 1',
        'Dimension 2',
        'Area',
        'Average Von Mises',
        'N-Sigma Von Mises',
        'RF Average Von Mises',
        'RF N-Sigma Von Mises',
        'RF_Most_Critical']
        loads_summary_current_BarStr = loads_summary_current_BarStr.merge(bar_summary_current_BarStr[[
            'Property ID',
            'sizing_flag']], how='left', on='Property ID')
        loads_summary_current_BarStr = loads_summary_current_BarStr[loads_summary_current_BarStr['sizing_flag'] == 1]
        loads_summary_current_BarStr = loads_summary_current_BarStr[['Subcase ID',
        'Property ID',
        'Material',
        'Allowable',
        'Temperature',
        'Bending Moment A1',
        'Bending Moment A2',
        'Bending Moment B1',
        'Bending Moment B2',
        'Shear Force 1',
        'Shear Force 2',
        'Axial Force',
        'Torque',
        'Dimension 1',
        'Dimension 2',
        'Area',
        'Average Von Mises',
        'N-Sigma Von Mises',
        'RF Average Von Mises',
        'RF N-Sigma Von Mises',
        'RF_Most_Critical']]
        sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_BarStr,'BarStr')
        rf_summary_table(common_input_file_location,output_dir,'BarStr',sized_rows,1)
    # except Exception as e:
    #     logfile.write('ERROR in BarStr Sizing \n')
    #     logfile.write(f'{e}\n')
    # DaDTS_B : Durability Screening Bar
    try:
        bar_summary_current_DaDTS_B = bar_summary_current[bar_summary_current["Critical Failure Mode"] == 'DaDTS_B' ]
        if len(bar_summary_current_DaDTS_B) > 0 and analysis_type_input['DaDTS_B'] == 1:
            print("rapid sizing for properties with critical failure mode: DaDTS_B")
            bar_summary_current_DaDTS_B['sizing_flag'] = 1
            loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
            loads_summary_current_DaDTS_B = loads_summary_current_bar[loads_summary_current_bar[0] == 'DaDTS_B' ]
            loads_summary_current_DaDTS_B=loads_summary_current_DaDTS_B.dropna(axis=1, how='all')
            loads_summary_current_DaDTS_B.columns = ['Failure Type',
            'Property ID',
            'Subcase ID',
            'Dimension 2',
            'Dimension 1',
            'Bending Moment A1',
            'Bending Moment A2',
            'Bending Moment B1',
            'Bending Moment B2',
            'Shear Force 1',
            'Shear Force 2',
            'Axial Force',
            'Torque',
            'Allowable',
            'N-Sigma Von Mises',
            'Average Von Mises',
            'RF Average Von Mises',
            'RF N-Sigma Von Mises',
            'RF_Most_Critical']
            loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B.merge(bar_summary_current_DaDTS_B[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B[loads_summary_current_DaDTS_B['sizing_flag'] == 1]
            loads_summary_current_DaDTS_B = loads_summary_current_DaDTS_B[[
            'Property ID',
            'Subcase ID',
            'Dimension 2',
            'Dimension 1',
            'Bending Moment A1',
            'Bending Moment A2',
            'Bending Moment B1',
            'Bending Moment B2',
            'Shear Force 1',
            'Shear Force 2',
            'Axial Force',
            'Torque',
            'Allowable',
            'N-Sigma Von Mises',
            'Average Von Mises',
            'RF Average Von Mises',
            'RF N-Sigma Von Mises',
            'RF_Most_Critical']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_DaDTS_B,'DaDTS_B')
            rf_summary_table(common_input_file_location,output_dir,'DaDTS_B',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in DaDTS_B Sizing \n')
        logfile.write(f'{e}\n')
        
    # StrCon : Stress Concentration
    try:
        web_summary_current_StrCon = web_summary_current[web_summary_current["Critical Failure Mode"] == 'StrCon' ]
        if len(web_summary_current_StrCon) > 0 and analysis_type_input['StrCon'] == 1:
            print("rapid sizing for properties with critical failure mode: StrCon")
            web_summary_current_StrCon['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_StrCon = loads_summary_current[loads_summary_current[0] == 'StrCon' ]
            loads_summary_current_StrCon=loads_summary_current_StrCon.dropna(axis=1, how='all')
            loads_summary_current_StrCon.columns = ['Failure Type',
            'Element ID',
            'Subcase ID',
            'Property ID',
            'Sx',
            'Sy',
            'Sxy',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            't',
            'Length',
            'Width',
            'Hole Geometry'
            'Dhole'
            'Dhole 2',
            'Kt',
            'Peak Stress',
            'Material',
            'Allowable',
            'Temperature',
            'RF']
            loads_summary_current_StrCon = loads_summary_current_StrCon.merge(web_summary_current_StrCon[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_StrCon = loads_summary_current_StrCon[loads_summary_current_StrCon['sizing_flag'] == 1]
            loads_summary_current_StrCon = loads_summary_current_StrCon[[
            'Element ID'
            'Subcase ID',
            'Property ID',
            'Sx',
            'Sy',
            'Sxy',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'Tx',
            'Ty',
            't',
            'Length',
            'Width',
            'Hole Geometry'
            'Dhole'
            'Dhole 2',
            'Kt',
            'Peak Stress',
            'Material',
            'Allowable',
            'Temperature',
            'RF']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_StrCon,'StrCon')
            rf_summary_table(common_input_file_location,output_dir,'StrCon',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in StrCon Sizing \n')
        logfile.write(f'{e}\n')
        
    # IrB2D : Interrivet Buckling for Shells
    try:
        web_summary_current_IrB2D = web_summary_current[web_summary_current["Critical Failure Mode"] == 'IrB2D' ]
        if len(web_summary_current_IrB2D) > 0 and analysis_type_input['IrB2D'] == 1:
            print("rapid sizing for properties with critical failure mode: IrB2D")
            web_summary_current_IrB2D['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_IrB2D = loads_summary_current[loads_summary_current[0] == 'IrB2D' ]
            loads_summary_current_IrB2D=loads_summary_current_IrB2D.dropna(axis=1, how='all')
            loads_summary_current_IrB2D.columns = ['Failure Type',
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Applied Load [N/mm]',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness']
            loads_summary_current_IrB2D = loads_summary_current_IrB2D.merge(web_summary_current_IrB2D[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_IrB2D = loads_summary_current_IrB2D[loads_summary_current_IrB2D['sizing_flag'] == 1]
            loads_summary_current_IrB2D = loads_summary_current_IrB2D[['Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Applied Load [N/mm]',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_IrB2D,'IrB2D')
            rf_summary_table(common_input_file_location,output_dir,'IrB2D',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in IrB2D Sizing \n')
        logfile.write(f'{e}\n')
    # IrB1D : Interrivet Buckling for Bars
    try:
        bar_summary_current_IrB1D = bar_summary_current[bar_summary_current["Critical Failure Mode"] == 'IrB1D' ]
        if len(bar_summary_current_IrB1D) > 0 and analysis_type_input['IrB1D'] == 1:
            print("rapid sizing for properties with critical failure mode: IrB1D")
            bar_summary_current_IrB1D['sizing_flag'] = 1
            loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
            loads_summary_current_IrB1D = loads_summary_current_bar[loads_summary_current_bar[0] == 'IrB1D' ]
            loads_summary_current_IrB1D=loads_summary_current_IrB1D.dropna(axis=1, how='all')
            loads_summary_current_IrB1D.columns = ['Failure Type','Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Nx',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness']
            loads_summary_current_IrB1D = loads_summary_current_IrB1D.merge(bar_summary_current_IrB1D[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_IrB1D = loads_summary_current_IrB1D[loads_summary_current_IrB1D['sizing_flag'] == 1]
            loads_summary_current_IrB1D = loads_summary_current_IrB1D[['Subcase ID',
            'Element ID',
            'Property ID',
            'Pin Specification',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Rivet pitch',
            'Strength Calculation',
            'Nx',
            'RF',
            'Cir, buckling coefficient',
            'Inter Rivet Buckling Allowable (MPa)',
            'B-Value Knock-Down Factor',
            'Plate Thickness']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_IrB1D,'IrB1D')
            rf_summary_table(common_input_file_location,output_dir,'IrB1D',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in IrB1D Sizing \n')
        logfile.write(f'{e}\n')    
    # Crpl : Crippling
    try:
        bar_summary_current_Crpl = bar_summary_current[bar_summary_current["Critical Failure Mode"] == 'Crpl' ]
        if len(bar_summary_current_Crpl) > 0 and analysis_type_input['Crpl'] == 1:
            print("rapid sizing for properties with critical failure mode: Crpl")
            bar_summary_current_Crpl['sizing_flag'] = 1
            loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
            loads_summary_current_Crpl = loads_summary_current_bar[loads_summary_current_bar[0] == 'Crpl' ]
            loads_summary_current_Crpl=loads_summary_current_Crpl.dropna(axis=1, how='all')
            loads_summary_current_Crpl.columns = ['Failure Type','Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'Section',
            'Type',
            'b1 (mm)',
            'b2 (mm)',
            'b3 (mm)',
            'b4 (mm)',
            'b5 (mm)',
            't1 (mm)',
            't2 (mm)',
            't3 (mm)',
            't4 (mm)',
            't5 (mm)',
            'R (mm)',
            'Allowable basis',
            'Axial Force',
            'RF',
            'Remarks',
            'Applied Stress',
            'Fcc',
            'Fcc1',
            'Fcc2',
            'Fcc3',
            'Fcc4',
            'Fcy']
            loads_summary_current_Crpl = loads_summary_current_Crpl.merge(bar_summary_current_Crpl[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_Crpl = loads_summary_current_Crpl[loads_summary_current_Crpl['sizing_flag'] == 1]
            loads_summary_current_Crpl = loads_summary_current_Crpl[['Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'Section',
            'Type',
            'b1 (mm)',
            'b2 (mm)',
            'b3 (mm)',
            'b4 (mm)',
            'b5 (mm)',
            't1 (mm)',
            't2 (mm)',
            't3 (mm)',
            't4 (mm)',
            't5 (mm)',
            'R (mm)',
            'Allowable basis',
            'Axial Force',
            'RF',
            'Remarks',
            'Applied Stress',
            'Fcc',
            'Fcc1',
            'Fcc2',
            'Fcc3',
            'Fcc4',
            'Fcy']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_Crpl,'Crpl')
            rf_summary_table(common_input_file_location,output_dir,'Crpl',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in Crpl Sizing \n')
        logfile.write(f'{e}\n')
    # LocBuck : Local Buckling
    try:
        bar_summary_current_LocBuck = bar_summary_current[bar_summary_current["Critical Failure Mode"] == 'LocBuck' ]
        if len(bar_summary_current_LocBuck) > 0 and analysis_type_input['LocBuck'] == 1:
            print("rapid sizing for properties with critical failure mode: LocBuck")
            bar_summary_current_LocBuck['sizing_flag'] = 1
            loads_summary_current_bar=pd.DataFrame(loads_summary_current_bar.values)
            loads_summary_current_LocBuck = loads_summary_current_bar[loads_summary_current_bar[0] == 'LocBuck' ]
            loads_summary_current_LocBuck = loads_summary_current_LocBuck.dropna(axis=1, how='all')
            loads_summary_current_LocBuck
            loads_summary_current_LocBuck['n1.1']=4
            loads_summary_current_LocBuck['n1.2']=4
            loads_summary_current_LocBuck['n1.3']=4
            loads_summary_current_LocBuck['n1.4']=4
            loads_summary_current_LocBuck.columns = ['Failure Type','Subcase ID',
            'Property ID',
            'Unloaded edges',
            'Loaded Edge',
            'a(mm)',
            'b(mm)',
            'Nx, flange (N/mm)',
            'Nx, web (N/mm)',
            'Transverse Shear Effect',
            'Stiffener Type',
            'Web Height',
            'Material',
            'Material 2',
            'n1',
            'n2',
            'n3',
            'n4',
            'Axial Load on Section',
            'RF',
            'Nx,critical (One edge free one edge SS)',
            'Nx,critical (Elastically Clamped)',
            'Nx,critical (Simply Supported)',
            'Cbv',
            'Remarks',
            'Nx,critical (Simply Supported) 2',
            'σxcritical (One edge free one edge SS)',
            'σxcritical (Elastically Clamped)',
            'σxcritical (Simply Supported)',
            'n1.1',
            'n1.2',
            'n1.3',
            'n1.4']
            loads_summary_current_LocBuck = loads_summary_current_LocBuck.merge(bar_summary_current_LocBuck[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_LocBuck = loads_summary_current_LocBuck[loads_summary_current_LocBuck['sizing_flag'] == 1]
            loads_summary_current_LocBuck = loads_summary_current_LocBuck[['Subcase ID',
            'Property ID',
            'Unloaded edges',
            'Loaded Edge',
            'a(mm)',
            'b(mm)',
            'Nx, flange (N/mm)',
            'Nx, web (N/mm)',
            'Transverse Shear Effect',
            'Stiffener Type',
            'Web Height',
            'Material',
            'Material 2',
            'n1',
            'n2',
            'n3',
            'n4',
            'n1.1',
            'n1.2',
            'n1.3',
            'n1.4',
            'Axial Load on Section',
            'RF',
            'Nx,critical (One edge free one edge SS)',
            'Nx,critical (Elastically Clamped)',
            'Nx,critical (Simply Supported)',
            'Cbv',
            'Remarks',
            'Nx,critical (Simply Supported) 2',
            'σxcritical (One edge free one edge SS)',
            'σxcritical (Elastically Clamped)',
            'σxcritical (Simply Supported)']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_LocBuck,'LocBuck')
            rf_summary_table(common_input_file_location,output_dir,'LocBuck',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in LocBuck Sizing \n')
        logfile.write(f'{e}\n')        
        
    # UNTCHD : Composite Unnotched Strength
    try:
        web_summary_current_UNTCHD = web_summary_current[web_summary_current["Critical Failure Mode"] == 'UNTCHD' ]
        if len(web_summary_current_UNTCHD) > 0 and analysis_type_input['UNTCHD'] == 1:
            print("rapid sizing for properties with critical failure mode: UNTCHD")
            web_summary_current_UNTCHD['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_UNTCHD = loads_summary_current[loads_summary_current[0] == 'UNTCHD' ]
            loads_summary_current_UNTCHD=loads_summary_current_UNTCHD.dropna(axis=1, how='all')
            loads_summary_current_UNTCHD.columns = ['Failure Type',
            'Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'RF',
            'Failure Type2',
            'Cen',
            'Cbv']
            loads_summary_current_UNTCHD = loads_summary_current_UNTCHD.merge(web_summary_current_UNTCHD[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_UNTCHD = loads_summary_current_UNTCHD[loads_summary_current_UNTCHD['sizing_flag'] == 1]
            loads_summary_current_UNTCHD = loads_summary_current_UNTCHD[['Subcase ID',
            'Element ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Nx',
            'Ny',
            'Nxy',
            'Mx',
            'My',
            'Mxy',
            'RF',
            'Failure Type2',
            'Cen',
            'Cbv']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_UNTCHD,'UNTCHD')
            rf_summary_table(common_input_file_location,output_dir,'UNTCHD',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in UNTCHD Sizing \n')
        logfile.write(f'{e}\n')
    # ERES : Edge Residual Strength
    try:
        web_summary_current_ERES = web_summary_current[web_summary_current["Critical Failure Mode"] == 'ERES' ]
        if len(web_summary_current_ERES) > 0 and analysis_type_input['ERES'] == 1:
            print("rapid sizing for properties with critical failure mode: ERES")
            web_summary_current_ERES['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_ERES = loads_summary_current[loads_summary_current[0] == 'ERES' ]
            loads_summary_current_ERES=loads_summary_current_ERES.dropna(axis=1, how='all')
            loads_summary_current_ERES.columns = ['Failure Type',
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Curvature',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'RF',
            'Critical Direction',
            'Compression Strain Allowable',
            'Tension Strain Allowable',
            'Cthickness',
            'Clayup',
            'Ccurvature',
            'Cdetectability',
            'Cen',
            'Cbv',
            'Applied Strain exx',
            'Applied Strain eyy',
            'Applied Strain gxy']
            loads_summary_current_ERES = loads_summary_current_ERES.merge(web_summary_current_ERES[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_ERES = loads_summary_current_ERES[loads_summary_current_ERES['sizing_flag'] == 1]
            loads_summary_current_ERES = loads_summary_current_ERES[['Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Curvature',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'RF',
            'Critical Direction',
            'Compression Strain Allowable',
            'Tension Strain Allowable',
            'Cthickness',
            'Clayup',
            'Ccurvature',
            'Cdetectability',
            'Cen',
            'Cbv',
            'Applied Strain exx',
            'Applied Strain eyy',
            'Applied Strain gxy']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_ERES,'ERES')
            rf_summary_table(common_input_file_location,output_dir,'ERES',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in ERES Sizing \n')
        logfile.write(f'{e}\n')
    # TRES : Transverse Residual Strength
    try:
        web_summary_current_TRES = web_summary_current[web_summary_current["Critical Failure Mode"] == 'TRES' ]
        if len(web_summary_current_TRES) > 0 and analysis_type_input['TRES'] == 1:
            print("rapid sizing for properties with critical failure mode: TRES")
            web_summary_current_TRES['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_TRES = loads_summary_current[loads_summary_current[0] == 'TRES' ]
            loads_summary_current_TRES=loads_summary_current_TRES.dropna(axis=1, how='all')
            loads_summary_current_TRES.columns = ['Failure Type',
            'Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Elastic Modulus',
            'Panel Width (mm)',
            'Stiffener Flange Width (mm)',
            'Impactor Diameter (mm)',
            'Impactor Material',
            'Impact Energy (J)',
            'Cut-off Dent Depth (mm)',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'Mx Average',
            'My Average',
            'Mxy Average',
            'RF',
            'Failure Direction',
            'Applied exx',
            'Applied eyy',
            'Applied gxy']
            loads_summary_current_TRES = loads_summary_current_TRES.merge(web_summary_current_TRES[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_TRES = loads_summary_current_TRES[loads_summary_current_TRES['sizing_flag'] == 1]
            loads_summary_current_TRES = loads_summary_current_TRES[['Subcase ID',
            'Property ID',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'ply_angle1',
            'ply_angle2',
            'ply_angle3',
            'ply_angle4',
            'aoff',
            'Temperature',
            'Environment',
            'Elastic Modulus',
            'Panel Width (mm)',
            'Stiffener Flange Width (mm)',
            'Impactor Diameter (mm)',
            'Impactor Material',
            'Impact Energy (J)',
            'Cut-off Dent Depth (mm)',
            'Nx Average',
            'Ny Average',
            'Nxy Average',
            'Mx Average',
            'My Average',
            'Mxy Average',
            'RF',
            'Failure Direction',
            'Applied exx',
            'Applied eyy',
            'Applied gxy']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_TRES,'TRES')
            rf_summary_table(common_input_file_location,output_dir,'TRES',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in TRES Sizing \n')
        logfile.write(f'{e}\n')        
    # ILSS : Interlaminar Shear Strength
    try: 
        web_summary_current_ILSS = web_summary_current[web_summary_current["Critical Failure Mode"] == 'ILSS' ]
        if len(web_summary_current_ILSS) > 0 and analysis_type_input['ILSS'] == 1:
            print("rapid sizing for properties with critical failure mode: ILSS")
            web_summary_current_ILSS['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_ILSS = loads_summary_current[loads_summary_current[0] == 'ILSS' ]
            loads_summary_current_ILSS=loads_summary_current_TRES.dropna(axis=1, how='all')
            loads_summary_current_ILSS.columns = ['Failure Type',
            'Element ID',
            'Property ID',
            'Subcase ID',
            'Tx',
            'Ty',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'Full Environment',
            'RF',
            'Critical Ply Number',
            'Critical Ply Direction',
            'Tau_xz',
            'Tau_yz',
            'Tau_13',
            'Tau_23']
            loads_summary_current_ILSS = loads_summary_current_ILSS.merge(web_summary_current_ILSS[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_ILSS = loads_summary_current_ILSS[loads_summary_current_ILSS['sizing_flag'] == 1]
            loads_summary_current_ILSS = loads_summary_current_ILSS[['Element ID',
            'Property ID',
            'Subcase ID',
            'Tx',
            'Ty',
            'Temperature',
            'Environment',
            'n1',
            'n2',
            'n3',
            'n4',
            'Material',
            'Full Environment',
            'RF',
            'Critical Ply Number',
            'Critical Ply Direction',
            'Tau_xz',
            'Tau_yz',
            'Tau_13',
            'Tau_23']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_ILSS,'ILSS')
            rf_summary_table(common_input_file_location,output_dir,'ILSS',sized_rows,1)
    except Exception as e:
        logfile.write('ERROR in ILSS Sizing \n')
        logfile.write(f'{e}\n')        
    # BuckOns : Buckling Onset (Ritz)
    try:
        web_summary_current_BuckOns = web_summary_current[web_summary_current["Critical Failure Mode"] == 'BuckOns' ]
        if len(web_summary_current_BuckOns) > 0 and analysis_type_input['BuckOns'] == 1:
            print("rapid sizing for properties with critical failure mode: BuckOns")
            web_summary_current_BuckOns['sizing_flag'] = 1
            loads_summary_current=pd.DataFrame(loads_summary_current.values)
            loads_summary_current_BuckOns = loads_summary_current[loads_summary_current[0] == 'BuckOns' ]
            loads_summary_current_BuckOns=loads_summary_current_BuckOns.dropna(axis=1, how='all')
            loads_summary_current_BuckOns.columns = ['Failure Type','Subcase ID',
            'Property ID',
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',  
            'Load Case Name',
            'NxU',
            'NxL',
            'NyU',
            'NyL',
            'Nxy',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff',
            'RF',
            'NxU Critical (N/mm)',
            'NyU Critical (N/mm)',
            'Nxy Critical (N/mm)',
            'Hole Reduction Factor']
            loads_summary_current_BuckOns = loads_summary_current_BuckOns.merge(web_summary_current_BuckOns[[
                'Property ID',
                'sizing_flag']], how='left', on='Property ID')
            loads_summary_current_BuckOns = loads_summary_current_BuckOns[loads_summary_current_BuckOns['sizing_flag'] == 1]
            loads_summary_current_BuckOns = loads_summary_current_BuckOns[['Subcase ID',
            'Property ID',
            'X Boundary Condition',
            'Y Boundary Condition',
            'Edge Restraint Definition',
            'Rotational Edge Fixity X (N/mm)',
            'Rotational Edge Fixity Y (N/mm)',
            'X Stiffener Material',
            'X Stiffener Type',
            'X Flange Definition for Restrained Condition',
            'X Flange Width (mm)',
            'n1 fx (ply1)',
            'n2 fx (ply2)',
            'n3 fx (ply3)',
            'n4 fx (ply4)',
            'X Web Width (mm)',
            'n1 wx (ply1)',
            'n2 wx (ply2)',
            'n3 wx (ply3)',
            'n4 wx (ply4)',
            'Y Stiffener Material',
            'Y Stiffener Type',
            'Y Flange Definition for Restrained Condition',
            'Y Flange Width (mm)',
            'n1 fy (ply1)',
            'n2 fy (ply2)',
            'n3 fy (ply3)',
            'n4 fy (ply4)',
            'Y Web Width (mm)',
            'n1 wy (ply1)',
            'n2 wy (ply2)',
            'n3 wy (ply3)',
            'n4 wy (ply4)',
            'Percent Fixity',
            'a (mm)',
            'b (mm)',
            'Rx (mm)',
            'Ry (mm)',  
            'Load Case Name',
            'NxU',
            'NxL',
            'NyU',
            'NyL',
            'Nxy',
            'Dhole (mm)',
            'Material',
            'n1',
            'n2',
            'n3',
            'n4',
            'aoff',
            'RF',
            'NxU Critical (N/mm)',
            'NyU Critical (N/mm)',
            'Nxy Critical (N/mm)',
            'Hole Reduction Factor']]
            sized_rows=sizer(stress_toolbox_path,output_dir,loads_summary_current_BuckOns,'BuckOns')
            rf_summary_table(common_input_file_location,output_dir,'BuckOns',sized_rows,1)    
    except Exception as e:
        logfile.write('ERROR in BuckOns Sizing \n')
        logfile.write(f'{e}\n')        
        
    
#%% Post-sizing RF Check
def psrfc(common_input_file_location,stress_toolbox_path,output_dir,failure_mode_input,run_or_read_rfcheck,output_names_rfcheck,run_or_read_flag,size_flag,stress_toolbox_sdwch,wb=None):
    # if size_flag[i_failure] == 2:
    print('Post-sizing RF Check started.')
    # read prop&thickness info , read inputs from analysis_details
    loads_summary_current = pd.read_excel(common_input_file_location, sheet_name='WSF_analysis_detail')
    loads_summary_current_bar = pd.read_excel(common_input_file_location, sheet_name='BSF_analysis_detail')
    web_summary_current_be = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary Backend')
    bar_summary_current_be = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary Backend')
    web_summary_current = pd.read_excel(common_input_file_location, sheet_name='Web RF Summary')
    bar_summary_current = pd.read_excel(common_input_file_location, sheet_name='Bar RF Summary')
    
    dimension_names = {
    'MtrStr':"t [mm]",
    'DaDTS_W':"Panel Thickness (mm)",
    'IrB2D':"STACK",
    'StrCon':"t",
    'BuckOns':"STACK",
    'BarStr':"Dimension 1",
    'DaDTS_B':"Dimension 1",
    'IrB1D':"n1",
    'Crpl':"t1 (mm)",
    'LocBuck':"STACK",
    'UNTCHD':"STACK",
    'ERES':"STACK",
    'TRES':"STACK",
    'ILSS':"STACK"
    }
    
    column_names = {
    'MtrStr':['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','t [mm]','Material','Allowable','Temperature','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'],
    'StrCon':['Element ID','Subcase ID','Property ID','Sx','Sy','Sxy','Nx','Ny','Nxy','Mx','My','Mxy','Tx','Ty','t','Length','Width','Hole Geometry','Dhole','Dhole 2','Hc / angle','Kt','Peak Stress','Material','Allowable','Temperature','RF'],
    'DaDTS_W':['Subcase ID','Property ID','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','Panel Thickness (mm)','Material','Allowable','Average Von Mises Z1','Average Von Mises Z2','N-Sigma Von Mises Z1','N-Sigma Von Mises Z2','RF Average Von Mises Z1','RF Average Von Mises Z2','RF N-Sigma Von Mises Z1','RF N-Sigma Von Mises Z2','RF_Most_Critical'],
    'IrB2D':['Subcase ID','Element ID','Property ID','Pin Specification','Material','n1','n2','n3','n4','ply_angle1','ply_angle2','ply_angle3','ply_angle4','aoff','Rivet pitch','Strength Calculation','Applied Load [N/mm]','RF','Cir, buckling coefficient','Inter Rivet Buckling Allowable (MPa)','B-Value Knock-Down Factor','Plate Thickness'],
    'BuckOns':['Subcase ID','Property ID','X Boundary Condition','Y Boundary Condition','Edge Restraint Definition','Rotational Edge Fixity X (N/mm)','Rotational Edge Fixity Y (N/mm)','X Stiffener Material','X Stiffener Type','X Flange Definition for Restrained Condition','X Flange Width (mm)','n1 fx (ply1)','n2 fx (ply2)','n3 fx (ply3)','n4 fx (ply4)','X Web Width (mm)','n1 wx (ply1)','n2 wx (ply2)','n3 wx (ply3)','n4 wx (ply4)','Y Stiffener Material','Y Stiffener Type','Y Flange Definition for Restrained Condition','Y Flange Width (mm)','n1 fy (ply1)','n2 fy (ply2)','n3 fy (ply3)','n4 fy (ply4)','Y Web Width (mm)','n1 wy (ply1)','n2 wy (ply2)','n3 wy (ply3)','n4 wy (ply4)','Percent Fixity','a (mm)','b (mm)','Rx (mm)','Ry (mm)','Load Case Name','NxU','NxL','NyU','NyL','Nxy','Dhole (mm)','Material','n1','n2','n3','n4','aoff','RF','NxU Critical (N/mm)','NyU Critical (N/mm)','Nxy Critical (N/mm)','Hole Reduction Factor'],
    'BarStr':['Subcase ID','Property ID','Material','Allowable','Temperature','Bending Moment A1','Bending Moment A2','Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Axial Force','Torque','Dimension 1','Dimension 2','Area','Average Von Mises','N-Sigma Von Mises','RF Average Von Mises','RF N-Sigma Von Mises','RF_Most_Critical'],
    'DaDTS_B':['Property ID','Subcase ID','Dimension 2','Dimension 1','Bending Moment A1','Bending Moment A2','Bending Moment B1','Bending Moment B2','Shear Force 1','Shear Force 2','Axial Force','Torque','Allowable','N-Sigma Von Mises','Average Von Mises','RF Average Von Mises','RF N-Sigma Von Mises','RF_Most_Critical'],
    'IrB1D':['Subcase ID','Element ID','Property ID','Pin Specification','Material','n1','n2','n3','n4','ply_angle1','ply_angle2','ply_angle3','ply_angle4','aoff','Rivet pitch','Strength Calculation','Nx','RF','Cir, buckling coefficient','Inter Rivet Buckling Allowable (MPa)','B-Value Knock-Down Factor','Plate Thickness'],
    'Crpl':['Subcase ID','Element ID','Property ID','Material','Section','Type','b1 (mm)','b2 (mm)','b3 (mm)','b4 (mm)','b5 (mm)','t1 (mm)','t2 (mm)','t3 (mm)','t4 (mm)','t5 (mm)','R (mm)','Allowable basis','Axial Force','RF','Remarks','Applied Stress','Fcc','Fcc1','Fcc2','Fcc3','Fcc4','Fcy'],
    'LocBuck':['Subcase ID','Property ID','Unloaded edges','Loaded Edge','a(mm)','b(mm)','Nx, flange (N/mm)','Nx, web (N/mm)','Transverse Shear Effect','Stiffener Type','Web Height','Material','Material 2','n1','n2','n3','n4','Axial Load on Section','RF','Nx,critical (One edge free one edge SS)','Nx,critical (Elastically Clamped)','Nx,critical (Simply Supported)','Cbv','Remarks','Nx,critical (Simply Supported) 2','σxcritical (One edge free one edge SS)','σxcritical (Elastically Clamped)','σxcritical (Simply Supported)'],
    'UNTCHD':['Subcase ID','Element ID','Property ID','Material','n1','n2','n3','n4','ply_angle1','ply_angle2','ply_angle3','ply_angle4','aoff','Temperature','Environment','Nx','Ny','Nxy','Mx','My','Mxy','RF','Failure Type2','Cen','Cbv'],
    'ERES':['Subcase ID','Property ID','Material','n1','n2','n3','n4','ply_angle1','ply_angle2','ply_angle3','ply_angle4','aoff','Temperature','Environment','Curvature','Nx Average','Ny Average','Nxy Average','RF','Critical Direction','Compression Strain Allowable','Tension Strain Allowable','Cthickness','Clayup','Ccurvature','Cdetectability','Cen','Cbv','Applied Strain exx','Applied Strain eyy','Applied Strain gxy'],
    'TRES':['Subcase ID','Property ID','Material','n1','n2','n3','n4','ply_angle1','ply_angle2','ply_angle3','ply_angle4','aoff','Temperature','Environment','Elastic Modulus','Panel Width (mm)','Stiffener Flange Width (mm)','Impactor Diameter (mm)','Impactor Material','Impact Energy (J)','Cut-off Dent Depth (mm)','Nx Average','Ny Average','Nxy Average','Mx Average','My Average','Mxy Average','RF','Failure Direction','Applied exx','Applied eyy','Applied gxy'],
    'ILSS':['Element ID','Property ID','Subcase ID','Tx','Ty','Temperature','Environment','n1','n2','n3','n4','Material','RF','Critical Ply Number','Critical Ply Direction']
    }
    

    bar_failure_mode_list = ['BarStr','IrB1D','Crpl','LocBuck','DaDTS_B']
    web_failure_mode_list = ['MtrStr','StrCon','IrB2D','BuckOns','DaDTS_W','UNTCHD','ERES','TRES','ILSS']
    # clear rf summary sheets
    if 2 in [size_flag.get(key) for key in bar_failure_mode_list]:
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        wb.sheets['Bar RF Summary'].range('B2','O9999').clear_contents()
        wb.save()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    # failure loop
    for i_failure in bar_failure_mode_list:
        if size_flag[i_failure] == 2:
            if run_or_read_rfcheck[i_failure] == 0:
                if failure_mode_input[i_failure] == 1:
                    print(str(i_failure) + " final RF check run")
                    loads_summary_current_bar_per_mode = loads_summary_current_bar[loads_summary_current_bar['Unnamed: 0'] == i_failure]
                    del loads_summary_current_bar_per_mode['Unnamed: 0']
                    # loads_summary_current_bar_per_mode=loads_summary_current_bar_per_mode.dropna(how='all',axis=1)
                    # loads_summary_current_bar_per_mode=loads_summary_current_bar_per_mode.fillna("")
                    i_dim_name = dimension_names[i_failure]
                    i_col_names = column_names[i_failure]
                    def_cols = loads_summary_current_bar_per_mode.columns
                    ii = 0
                    for ii_col in i_col_names:
                        ii_ren_col = def_cols[ii]
                        loads_summary_current_bar_per_mode = loads_summary_current_bar_per_mode.rename(columns={ii_ren_col:ii_col})
                        ii = ii + 1
                    loads_summary_current_bar_per_mode = loads_summary_current_bar_per_mode[i_col_names]
                    loads_summary_current_bar_per_mode=loads_summary_current_bar_per_mode.drop_duplicates(subset=['Property ID','Subcase ID'])
                    # loads_summary_current_bar_per_mode = loads_summary_current_bar_per_mode.merge(web_summary_current_be[['Property ID','Critical Thickness']], how='left',on='Property ID')
                    loads_summary_current_bar_per_mode= loads_summary_current_bar_per_mode.merge(bar_summary_current_be[['Property ID','Critical Thickness']], how='left',on='Property ID')
                    if i_dim_name != "STACK":
                        if i_failure == "IrB1D":
                            loads_summary_current_bar_per_mode[i_dim_name] = loads_summary_current_bar_per_mode['Critical Thickness']*10
                        else:
                            loads_summary_current_bar_per_mode[i_dim_name] = loads_summary_current_bar_per_mode['Critical Thickness']
                    elif i_dim_name == "STACK":    
                        loads_summary_current_bar_per_mode1 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == '2050-T84 (L,LT,45)  (3.0-4.0 in.) ' ]
                        loads_summary_current_bar_per_mode2 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == 'Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']
                        loads_summary_current_bar_per_mode3 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == '7050-T7451 (L,LT) (3.0-4.0 in.) ' ]
                        loads_summary_current_bar_per_mode4 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == 'IM7/M91 194 g/m^2']
                        loads_summary_current_bar_per_mode5 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == 'IM7/M91 145 g/m^2']
                        loads_summary_current_bar_per_mode6 = loads_summary_current_bar_per_mode[loads_summary_current_bar_per_mode['Material'] == 'AS4c/M21 T2 285 g/m^2']
                        
                        if len(loads_summary_current_bar_per_mode1) != 0:
                            loads_summary_current_bar_per_mode1['n2'] = ((loads_summary_current_bar_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode1['n3'] = ((loads_summary_current_bar_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode1['n4'] = ((loads_summary_current_bar_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode1['n1'] = ((loads_summary_current_bar_per_mode1['Critical Thickness']*10 - (loads_summary_current_bar_per_mode1['n2'] + loads_summary_current_bar_per_mode1['n3'] + loads_summary_current_bar_per_mode1['n4'])).apply(np.ceil)).astype(int)
                            
                        if len(loads_summary_current_bar_per_mode2) != 0:
                            loads_summary_current_bar_per_mode2['n2'] = ((loads_summary_current_bar_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode2['n3'] = ((loads_summary_current_bar_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode2['n4'] = ((loads_summary_current_bar_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode2['n1'] = ((loads_summary_current_bar_per_mode2['Critical Thickness']*10 - (loads_summary_current_bar_per_mode2['n2'] + loads_summary_current_bar_per_mode2['n3'] + loads_summary_current_bar_per_mode2['n4'])).apply(np.ceil)).astype(int)
                            
                        if len(loads_summary_current_bar_per_mode3) != 0:
                            loads_summary_current_bar_per_mode3['n2'] = ((loads_summary_current_bar_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode3['n3'] = ((loads_summary_current_bar_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode3['n4'] = ((loads_summary_current_bar_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)).astype(int)
                            loads_summary_current_bar_per_mode3['n1'] = ((loads_summary_current_bar_per_mode3['Critical Thickness']*10 - (loads_summary_current_bar_per_mode3['n2'] + loads_summary_current_bar_per_mode3['n3'] + loads_summary_current_bar_per_mode3['n4'])).apply(np.ceil)).astype(int)
                        
                        if len(loads_summary_current_bar_per_mode4) != 0:
                            loads_summary_current_bar_per_mode4['n2'] = ((loads_summary_current_bar_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode4['n3'] = ((loads_summary_current_bar_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode4['n4'] = ((loads_summary_current_bar_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode4['n1'] = ((loads_summary_current_bar_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                        
                        if len(loads_summary_current_bar_per_mode5) != 0:
                            loads_summary_current_bar_per_mode5['n2'] = ((loads_summary_current_bar_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode5['n3'] = ((loads_summary_current_bar_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode5['n4'] = ((loads_summary_current_bar_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode5['n1'] = ((loads_summary_current_bar_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                        
                        if len(loads_summary_current_bar_per_mode6) != 0:
                            loads_summary_current_bar_per_mode6['n2'] = ((loads_summary_current_bar_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode6['n3'] = ((loads_summary_current_bar_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode6['n4'] = ((loads_summary_current_bar_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                            loads_summary_current_bar_per_mode6['n1'] = ((loads_summary_current_bar_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                        
                        # Merge new thickness with analysis detail data
                        loads_summary_current_bar_per_mode = pd.concat([loads_summary_current_bar_per_mode1,loads_summary_current_bar_per_mode2,loads_summary_current_bar_per_mode3,loads_summary_current_bar_per_mode4,loads_summary_current_bar_per_mode5],axis=0)    
                        
                    if i_failure in list(['MtrStr','BarStr','DaDTS_W','DaDTS_B']):
                        rf_table=dataframe_arrangement(output_dir,loads_summary_current_bar_per_mode,i_failure,analysis_type="detailed sizing")    
                    else:
                        app2 = xw.App(visible=False)
                        wb2 = xw.Book(stress_toolbox_path)
                        rf_table=stress_toolbox_bridge(stress_toolbox_path,output_dir,loads_summary_current_bar_per_mode,i_failure,wb2,'detailed sizing')
                        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
                    rf_summary_table(common_input_file_location,output_dir,i_failure,rf_table,2,run_or_read_flag)
            elif run_or_read_rfcheck[i_failure] == 1:
                print(str(i_failure) + " final RF check read")
                rf_table = pd.read_csv(output_dir+'\\'+output_names_rfcheck[i_failure], sep=',')
                rf_summary_table(common_input_file_location,output_dir,i_failure,rf_table,2,run_or_read_flag)
    
    # clear rf summary sheets
    if 2 in [size_flag.get(key) for key in web_failure_mode_list]:
        app = xw.App(visible=False)
        wb = xw.Book(common_input_file_location)
        wb.sheets['Web RF Summary'].range('B2','AA9999').clear_contents()
        wb.save()
        os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    for i_failure in web_failure_mode_list:
        if size_flag[i_failure] == 2 or i_failure in ["ILSS"]:
            if size_flag[i_failure] == 2 or i_failure in ["ILSS"]:
                if run_or_read_rfcheck[i_failure] == 0:
                    if failure_mode_input[i_failure] == 1:
                        print(str(i_failure) + " final RF check run")
                        loads_summary_current_web_per_mode = loads_summary_current[loads_summary_current['Unnamed: 0'] == i_failure]
                        del loads_summary_current_web_per_mode['Unnamed: 0']
                        # loads_summary_current_web_per_mode=loads_summary_current_web_per_mode.dropna(axis=1)
                        i_dim_name = dimension_names[i_failure]
                        i_col_names = column_names[i_failure]
                        def_cols = loads_summary_current_web_per_mode.columns
                        ii = 0
                        for ii_col in i_col_names:
                            ii_ren_col = def_cols[ii]
                            loads_summary_current_web_per_mode = loads_summary_current_web_per_mode.rename(columns={ii_ren_col:ii_col})
                            ii = ii + 1
                        loads_summary_current_web_per_mode = loads_summary_current_web_per_mode[i_col_names]
                        loads_summary_current_web_per_mode=loads_summary_current_web_per_mode.drop_duplicates(subset=['Property ID','Subcase ID'])
                        # loads_summary_current_web_per_mode = loads_summary_current_web_per_mode.merge(web_summary_current_be[['Property ID','Critical Thickness']], how='left',on='Property ID')
                        loads_summary_current_web_per_mode= loads_summary_current_web_per_mode.merge(web_summary_current_be[['Property ID','Critical Thickness']], how='left',on='Property ID')
                        if i_dim_name != "STACK":
                            loads_summary_current_web_per_mode[i_dim_name] = loads_summary_current_web_per_mode['Critical Thickness']
                        elif i_dim_name == "STACK":    
                            loads_summary_current_web_per_mode1 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == '2050-T84 (L,LT,45)  (3.0-4.0 in.) ' ]
                            loads_summary_current_web_per_mode2 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == 'Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) ']
                            loads_summary_current_web_per_mode3 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == '7050-T7451 (L,LT) (3.0-4.0 in.) ' ]
                            loads_summary_current_web_per_mode4 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == 'IM7/M91 194 g/m^2']
                            loads_summary_current_web_per_mode5 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == 'IM7/M91 145 g/m^2']
                            loads_summary_current_web_per_mode6 = loads_summary_current_web_per_mode[loads_summary_current_web_per_mode['Material'] == 'AS4c/M21 T2 285 g/m^2']
                            
                            if len(loads_summary_current_web_per_mode1) != 0:
                                loads_summary_current_web_per_mode1['n2'] = (loads_summary_current_web_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode1['n3'] = (loads_summary_current_web_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode1['n4'] = (loads_summary_current_web_per_mode1['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode1['n1'] = (loads_summary_current_web_per_mode1['Critical Thickness']*10 - (loads_summary_current_web_per_mode1['n2'] + loads_summary_current_web_per_mode1['n3'] + loads_summary_current_web_per_mode1['n4'])).apply(np.ceil)
                                
                            if len(loads_summary_current_web_per_mode2) != 0:
                                loads_summary_current_web_per_mode2['n2'] = (loads_summary_current_web_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode2['n3'] = (loads_summary_current_web_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode2['n4'] = (loads_summary_current_web_per_mode2['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode2['n1'] = (loads_summary_current_web_per_mode2['Critical Thickness']*10 - (loads_summary_current_web_per_mode2['n2'] + loads_summary_current_web_per_mode2['n3'] + loads_summary_current_web_per_mode2['n4'])).apply(np.ceil)
                                
                            if len(loads_summary_current_web_per_mode3) != 0:
                                loads_summary_current_web_per_mode3['n2'] = (loads_summary_current_web_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode3['n3'] = (loads_summary_current_web_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode3['n4'] = (loads_summary_current_web_per_mode3['Critical Thickness'] / 4 * 10).apply(np.floor)
                                loads_summary_current_web_per_mode3['n1'] = (loads_summary_current_web_per_mode3['Critical Thickness']*10 - (loads_summary_current_web_per_mode3['n2'] + loads_summary_current_web_per_mode3['n3'] + loads_summary_current_web_per_mode3['n4'])).apply(np.ceil)
                            
                            if len(loads_summary_current_web_per_mode4) != 0:
                                # tot_stack = 
                                # loads_summary_current_web_per_mode4['Critical Thickness'] = loads_summary_current_web_per_mode4['Critical Thickness'].apply(lambda x : tot_stack if pd.isnull(x)==True else x)
                                for i in range(len(loads_summary_current_web_per_mode4['Critical Thickness'])):
                                    if pd.isnull(loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i]) == True:
                                        loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i] = (loads_summary_current_web_per_mode4['n1'].iloc[i] + loads_summary_current_web_per_mode4['n2'].iloc[i] + loads_summary_current_web_per_mode4['n3'].iloc[i] + loads_summary_current_web_per_mode4['n4'].iloc[i])*0.184
                                loads_summary_current_web_per_mode4['n2'] = ((loads_summary_current_web_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode4['n3'] = ((loads_summary_current_web_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode4['n4'] = ((loads_summary_current_web_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode4['n1'] = ((loads_summary_current_web_per_mode4['Critical Thickness'] / 0.184/4).astype(int)).apply(np.ceil)
                            
                            if len(loads_summary_current_web_per_mode5) != 0:
                                for i in range(len(loads_summary_current_web_per_mode4['Critical Thickness'])):
                                    if pd.isnull(loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i]) == True:
                                        loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i] = (loads_summary_current_web_per_mode4['n1'].iloc[i] + loads_summary_current_web_per_mode4['n2'].iloc[i] + loads_summary_current_web_per_mode4['n3'].iloc[i] + loads_summary_current_web_per_mode4['n4'].iloc[i])*0.184
                                loads_summary_current_web_per_mode5['n2'] = ((loads_summary_current_web_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode5['n3'] = ((loads_summary_current_web_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode5['n4'] = ((loads_summary_current_web_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode5['n1'] = ((loads_summary_current_web_per_mode5['Critical Thickness'] / 0.132/4).astype(int)).apply(np.ceil)
                            
                            if len(loads_summary_current_web_per_mode6) != 0:
                                for i in range(len(loads_summary_current_web_per_mode4['Critical Thickness'])):
                                    if pd.isnull(loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i]) == True:
                                        loads_summary_current_web_per_mode4['Critical Thickness'].iloc[i] = (loads_summary_current_web_per_mode4['n1'].iloc[i] + loads_summary_current_web_per_mode4['n2'].iloc[i] + loads_summary_current_web_per_mode4['n3'].iloc[i] + loads_summary_current_web_per_mode4['n4'].iloc[i])*0.184
                                loads_summary_current_web_per_mode6['n2'] = ((loads_summary_current_web_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode6['n3'] = ((loads_summary_current_web_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode6['n4'] = ((loads_summary_current_web_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                                loads_summary_current_web_per_mode6['n1'] = ((loads_summary_current_web_per_mode6['Critical Thickness'] / 0.31/4).astype(int)).apply(np.ceil)
                            
                            # Merge new thickness with analysis detail data
                            loads_summary_current_web_per_mode = pd.concat([loads_summary_current_web_per_mode1,loads_summary_current_web_per_mode2,loads_summary_current_web_per_mode3,loads_summary_current_web_per_mode4,loads_summary_current_web_per_mode5],axis=0)    
                            
                        if i_failure in list(['MtrStr','BarStr','DaDTS_W','DaDTS_B']):
                            rf_table=dataframe_arrangement(output_dir,loads_summary_current_web_per_mode,i_failure,analysis_type="detailed sizing")  
                        elif i_failure == "StrCon":
                            rf_table=dataframe_arrangement(output_dir,loads_summary_current_web_per_mode,i_failure,analysis_type="detailed sizing")  
                            app2 = xw.App(visible=False)
                            wb2 = xw.Book(stress_toolbox_path)
                            rf_table=stress_toolbox_bridge(stress_toolbox_path,output_dir,rf_table,i_failure,wb2,'detailed sizing')
                            os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
                        elif i_failure == "ILSS":
                            app2 = xw.App(visible=False)
                            wb2 = xw.Book(stress_toolbox_sdwch)
                            rf_table=stress_toolbox_bridge(stress_toolbox_sdwch,output_dir,loads_summary_current_web_per_mode,i_failure,wb2,'detailed sizing')
                            os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
                        else:
                            app2 = xw.App(visible=False)
                            wb2 = xw.Book(stress_toolbox_path)
                            rf_table=stress_toolbox_bridge(stress_toolbox_path,output_dir,loads_summary_current_web_per_mode,i_failure,wb2,'detailed sizing')
                            os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
                            
                        
                        rf_summary_table(common_input_file_location,output_dir,i_failure,rf_table,2,run_or_read_flag)
                        
                        
                        
                        
                elif run_or_read_rfcheck[i_failure] == 1:
                    print(str(i_failure) + " final RF check read")
                    rf_table = pd.read_csv(output_dir+'\\'+output_names_rfcheck[i_failure], sep=',')
                    rf_summary_table(common_input_file_location,output_dir,i_failure,rf_table,2,run_or_read_flag) 
    # if size_flag[i_failure] == 2:
    print('Post-sizing RF Check finished.')
        
#%% S2D format
def s2d_format(common_input_file_location,output_dir):
    
    tags_df = pd.read_excel(common_input_file_location,sheet_name='s2d_tags')
    anno = tags_df['Annotations']
    web_input = pd.read_excel(common_input_file_location,sheet_name='Web Sizing Form')
    web_input_mat = web_input[['Property ID','Material']]
    bar_input = pd.read_excel(common_input_file_location,sheet_name='Bar Sizing Form')
    bar_input_mat = bar_input[['Property ID','Material']]
    input_mat = pd.concat([web_input_mat,bar_input_mat],axis=0)
    bar_input = bar_input[['Property ID','Width [mm]']]
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '2050' if x =="2050-T84 (L,LT,45)  (3.0-4.0 in.) " else x)
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '7050' if x =="7050-T7451 (L,LT) (3.0-4.0 in.) " else x)
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '164' if x =="Ti-6Al-4V Annealed (L,LT)  (2.0-4.0 in.) " else x)
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '194' if x =="IM7/M91 194 g/m^2" else x)
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '145' if x =="IM7/M91 145 g/m^2" else x)
    input_mat['Material'] = input_mat['Material'].apply(lambda x : '285' if x =="AS4c/M21 T2 285 g/m^2" else x)
    
    web_rf_summary = pd.read_excel(common_input_file_location,sheet_name='Web RF Summary')
    bar_rf_summary = pd.read_excel(common_input_file_location,sheet_name='Bar RF Summary')
    web_old_cols = web_rf_summary.columns
    bar_old_cols = bar_rf_summary.columns
    web_new_cols = ['Property ID','Thickness-Float_1','RF-Float_2',
                    'Critical Loadcase-Int','Critical Failure Mode-Str',
                    'MtrStr RF-Float_2','MtrStr Loadcase-Int',
                    'StrCon RF-Float_2','StrCon Loadcase-Int',
                    'IrB2D RF-Float_2','IrB2D Loadcase-Int',
                    'BuckOns RF-Float_2','BuckOns Loadcase-Int',
                    'UNTCHD RF-Float_2','UNTCHD Loadcase-Int',
                    'ERES RF-Float_2','ERES Loadcase-Int',
                    'TRES RF-Float_2','TRES Loadcase-Int',
                    'COH RF-Float_2','COH Loadcase-Int',
                    'ILSS RF-Float_2','ILSS Loadcase-Int',
                    'SDWCH RF-Float_2','SDWCH Loadcase-Int',
                    'DaDTS_W RF-Float_2','DaDTS_W Loadcase-Int']
    bar_new_cols = ['Property ID','Thickness-Float_1','RF-Float_2',
                    'Critical Loadcase-Int','Critical Failure Mode-Str',
                    'BarStr RF-Float_2','BarStr Loadcase-Int',
                    'IrB1D RF-Float_2','IrB1D Loadcase-Int',
                    'Crpl RF-Float_2','Crpl Loadcase-Int',
                    'LocBuck RF-Float_2','LocBuck Loadcase-Int',
                    'DaDTS_B RF-Float_2','DaDTS_B Loadcase-Int']    
    for i_web_col in range(len(web_new_cols)):
        web_rf_summary=web_rf_summary.rename(columns={web_old_cols[i_web_col]:web_new_cols[i_web_col]})
    
    for i_bar_col in range(len(bar_new_cols)):
        bar_rf_summary=bar_rf_summary.rename(columns={bar_old_cols[i_bar_col]:bar_new_cols[i_bar_col]})
    
    rf_summary_major = pd.concat([web_rf_summary,bar_rf_summary],axis=0)
    rf_summary_major=rf_summary_major.fillna("")
    anno=anno.dropna()
    anno = anno.reset_index(drop=True)
    rf_summary_major = pd.concat([rf_summary_major,anno],axis=1)
    rf_summary_major = rf_summary_major.merge(bar_input,on='Property ID',how='left')
    rf_summary_major = rf_summary_major.rename(columns={'Width [mm]':'Height-int'})
    rf_summary_major = rf_summary_major.merge(input_mat,on='Property ID',how='left')
    rf_summary_major = rf_summary_major.rename(columns={'Material':'Material-int'})
    rf_summary_major=rf_summary_major.fillna("")
    rf_summary_major.to_excel(output_dir+"\\S2D.xlsx",sheet_name="Properties",index=False)
    
    del tags_df['Annotations']
    tags_df=tags_df.fillna("")
    with pd.ExcelWriter(output_dir+"\\S2D.xlsx",mode='a') as writer:
        tags_df.to_excel(writer, sheet_name='Revision',index=False)  
        
    
    return rf_summary_major
    # create_fill_dir(df,failure_type,output_dir,cnt_1,prop_id,folder_type):

#%% RF Summary Analytics
def rf_summary_analytics(rf_summary):
    critical_failure_type_list = rf_summary['Critical Failure Mode-Str'].drop_duplicates()
#%% GUI
def input_settings(common_input_file_location):
    dirs = pd.read_excel(common_input_file_location, sheet_name='Input Settings')
    dirs.columns = ['1','2','3','4','5','6','7','8']
    failure_mode_list=dirs['2'].dropna()
    failure_mode_input_list=dirs['3'].dropna()
    failure_mode_input_list=failure_mode_input_list.drop(labels=[0])
    run_or_read_list=dirs['4'].dropna()
    run_or_read_list=run_or_read_list.drop(labels=[0])
    sizing_flag_list=dirs['5'].dropna()
    sizing_flag_list=sizing_flag_list.drop(labels=[0])
    loadcase_reduction_flag_list=dirs['6'].dropna()
    loadcase_reduction_flag_list=loadcase_reduction_flag_list.drop(labels=[0])
    run_or_read_sizing_list=dirs['7'].dropna()
    run_or_read_sizing_list=run_or_read_sizing_list.drop(labels=[0])
    run_or_read_rfcheck_list=dirs['8'].dropna()
    run_or_read_rfcheck_list=run_or_read_rfcheck_list.drop(labels=[0])
    failure_mode_input = dict(zip(list(failure_mode_list),list(failure_mode_input_list)))
    run_or_read = dict(zip(list(failure_mode_list),list(run_or_read_list)))
    analysis_type_input = dict(zip(list(failure_mode_list),list(sizing_flag_list)))
    loadcase_reduction_flag = dict(zip(list(failure_mode_list),list(loadcase_reduction_flag_list)))
    run_or_read_sizing = dict(zip(list(failure_mode_list),list(run_or_read_sizing_list)))
    run_or_read_rfcheck = dict(zip(list(failure_mode_list),list(run_or_read_rfcheck_list)))
    # failure_mode_inpu()
    # failure_mode_input
    return failure_mode_input,run_or_read,analysis_type_input,loadcase_reduction_flag,run_or_read_sizing,run_or_read_rfcheck
    


def Select_File(Text_Line):
    root=tk.Tk()
    root.withdraw()
    file_path=filedialog.askopenfilename(title=Text_Line)
    root.destroy()
    print(file_path)
    return file_path

#%% MAIN  
############### MAIN ##############

common_input_file_location_array = np.array([Select_File('SELECT ASC TOOLBOX INPUT EXCEL')])
failure_mode_input,run_or_read,analysis_type_input,loadcase_reduction_flag,run_or_read_sizing,run_or_read_rfcheck = input_settings(common_input_file_location_array[0])

output_names = {
    'MtrStr':"Material_Strength.csv",
    'DaDTS_W':"Durability_Screening_Web.csv",
    'IrB2D':"Interrivet_Buckling_2D_Summary.csv",
    'StrCon':"Stress_Concentration_Summary.csv",
    'BuckOns':"Buckling_Onset.csv",
    'BarStr':"Bar_Strength.csv",
    'DaDTS_B':"Durability_Screening_Bar.csv",
    'IrB1D':"Interrivet_Buckling_1D_Summary.csv",
    'Crpl':"Metallic_Crippling_Summary.csv",
    'LocBuck':"Local_Buckling_Summary.csv",
    'UNTCHD':"Composite_Unnotched_Strength_Summary.csv",
    'ERES':"Composite_Edge_Residual_Strength_Summary.csv",
    'TRES':"Composite_Transverse_Residual_Strength_Summary.csv",
    'COH':"Composite_Open_Hole_Summary.csv",
    'SDWCH_E':"Sandwich_Summary_All.csv",
    'SDWCH_P':"Sandwich_Summary_Average.csv",
    'ILSS':"Interlaminar_Shear_Strength.csv"
    }
output_names_rfcheck = {
    'MtrStr':"Material_Strength_Final_RF_Check.csv",
    'StrCon':"Stress_Concentration_Final_RF_Check.csv",
    'DaDTS_W':"Durability_Screening_Web_Final_RF_Check.csv",
    'IrB2D':"Interrivet_Buckling_2D_Final_RF_Check.csv",
    'BuckOns':"Buckling_Onset_Final_RF_Check.csv",
    'BarStr':"Bar_Strength_Final_RF_Check.csv",
    'DaDTS_B':"Durability_Screening_Bar_Final_RF_Check.csv",
    'IrB1D':"Interrivet_Buckling_1D_Final_RF_Check.csv",
    'Crpl':"Metallic_Crippling_Final_RF_Check.csv",
    'LocBuck':"Local_Buckling_Final_RF_Check.csv",
    'UNTCHD':"Composite_Unnotched_Strength_Final_RF_Check.csv",
    'ERES':"Composite_Edge_Residual_Strength_Final_RF_Check.csv",
    'TRES':"Composite_Transverse_Residual_Strength_Final_RF_Check.csv",
    'ILSS':"Interlaminar_Shear_Strength.csv"
    }
output_names_sizing = {
    'MtrStr':"Material_Strength_sized.csv",
    'StrCon':"Stress_Concentration_sized.csv",
    'DaDTS_W':"Durability_Screening_Web_sized.csv",
    'IrB2D':"Interrivet_Buckling_2D_sized.csv",
    'BuckOns':"Buckling_Onset_sized.csv",
    'BarStr':"Bar_Strength_sized.csv",
    'DaDTS_B':"Durability_Screening_Bar_sized.csv",
    'IrB1D':"Interrivet_Buckling_1D_sized.csv",
    'Crpl':"Metallic_Crippling_sized.csv",
    'LocBuck':"Local_Buckling_sized.csv",
    'UNTCHD':"Unnotched_Strength_sized.csv",
    'ERES':"Edge_Residual_Strength_sized.csv",
    'TRES':"Transverse_Residual_Strength_sized.csv",
    }

logfile_name = r"logfile.txt"
log_index = 0
while os1.path.isfile(logfile_name) == True:
    log_index = log_index + 1
    logfile_name = f"logfile{log_index}.txt"
logfile=open(logfile_name,'a')
time_el = []
t0in=time.time()
project_counter = 0
assy_count = 0
size_flag = 0
MJ_size_flag = 0
for common_input_file_location in common_input_file_location_array:
    count_failure_modes = 0
    # app = xw.App(visible=False)
    # wb_input = xw.Book(common_input_file_location)
    for i_failure_mode in run_or_read:
            
        if failure_mode_input[i_failure_mode] == 1:
            # try:
            count_failure_modes = count_failure_modes + 1
            t1in=time.time()  
            filename,filename_h5,stress_toolbox_path,output_dir,ritz_batch_exe_dir,stress_toolbox_sdwch,load_file_format = dir_read(common_input_file_location,i_failure_mode)
            if run_or_read[i_failure_mode] == 0:
                rf_table = failure_types(filename,filename_h5,load_file_format,common_input_file_location,output_dir,stress_toolbox_path,i_failure_mode,loadcase_reduction_flag[i_failure_mode],stress_toolbox_sdwch) 
            elif run_or_read[i_failure_mode] == 1:
                rf_table = pd.read_csv(output_dir+'\\'+output_names[i_failure_mode], sep=',')
            if i_failure_mode == 'SDWCH_E' or i_failure_mode == 'SDWCH_P':
                rf_table = pd.read_csv(output_dir+'\\'+output_names[i_failure_mode], sep=',')
            if len(rf_table) != 0: 
                print(i_failure_mode + " summary table fill")
                rf_summary_table(common_input_file_location,output_dir,i_failure_mode,rf_table,0,run_or_read[i_failure_mode])
                t1out=time.time() 
            time_el.append(i_failure_mode + " time elapsed: " + str(t1out-t1in) +" sec")
            # except Exception as e:
            #     time_el.append(i_failure_mode + " time elapsed: NaN sec")
            #     logfile.write('ERROR in failure mode '+f'{i_failure_mode}'+' RF Calculation \n')
            #     logfile.write(f'{e}\n')
                # logfile.close()
    project_counter = project_counter + 1
    # os1.system("TASKKILL /im EXCEL.exe /t /f >nul 2>&1")
    

    sizer_setup(common_input_file_location,stress_toolbox_path,output_dir,analysis_type_input,logfile,output_names_sizing,run_or_read_sizing)


    detailed_sizing_setup(common_input_file_location,stress_toolbox_path,output_dir,analysis_type_input,logfile,output_names_sizing,run_or_read_sizing)

    # try:
    t1in=time.time()  
    psrfc(common_input_file_location,stress_toolbox_path,output_dir,failure_mode_input,run_or_read_rfcheck,output_names_rfcheck,run_or_read[i_failure_mode],analysis_type_input,stress_toolbox_sdwch)
    t1out=time.time() 
    logfile.write("post-sizing RF check time elapsed: " + str(t1out-t1in) +" sec")
    # except Exception as e:
    #     logfile.write(r'Error in post-sizing rf check')
        # logfile.close()
    logfile.write(str(project_counter)+'\n\n')
    for i in range(count_failure_modes):
        logfile.write(time_el[i+(project_counter - 1)]+'\n')
    # rf_summary_major=s2d_format(common_input_file_location,output_dir)
    # rf_summary_analytics(rf_summary_major)
        # logfile.close()
    
t0out=time.time()

logfile.write("Total time elapsed: " + str(t0out-t0in) +" sec\n\n")
logfile.close()

