import pandas as pd
import os
import xlsxwriter
import settings
from extra_class import ReturnValueThread
from datetime import datetime
import warnings

# Suppress specific warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

def read_file(file_names: list[str]) -> dict:
    
    #read excel files
    file_list = {}

    for file_name in file_names:

        #read given excel file and sheet
        sheet_list = {}

        directory_path = os.getcwd()
        xls = pd.ExcelFile(os.path.join(directory_path, "input", file_name))
        sheets = pd.read_excel(xls, None)

        for df in sheets:
        
            site_info = {}
            try:
                site_info['fileName'] = file_name
                site_info['sheetName'] = df
                site_info['area'] = sheets[df].iloc[6,2]
                site_info['site'] = sheets[df].iloc[7,2]
                site_info['address'] = sheets[df].iloc[8,2]
                site_info['location'] = sheets[df].iloc[9,2]
                site_info['ModelNum'] = sheets[df].iloc[11,2]
                site_info['SerialNum'] = sheets[df].iloc[11,5]
                site_info['description'] = sheets[df].iloc[12,2]
                site_info['manufacturer'] = sheets[df].iloc[13,2]
                site_info['tagName'] = sheets[df].iloc[14,2]
                site_info['assetNum'] = sheets[df].iloc[15,2]
                site_info['calDate'] = sheets[df].iloc[3,11]
                site_info['calMinRange'] = sheets[df].iloc[11,12]
                site_info['calMaxRange'] = sheets[df].iloc[11,14]
                site_info['calUnits'] = sheets[df].iloc[11,15]
                site_info['outputLow'] = sheets[df].iloc[12,12]
                site_info['outputHigh'] = sheets[df].iloc[12,14]
                site_info['outputUnits'] = sheets[df].iloc[12,15]
                site_info['measuringMinRange'] = sheets[df].iloc[14,12]
                site_info['measuringMaxRange'] = sheets[df].iloc[14,14]
                site_info['measuringUnits'] = sheets[df].iloc[14,15]
                site_info['mpeValue'] = sheets[df].iloc[15,13]
                site_info['mpeType'] = sheets[df].iloc[15,15]
                site_info['tool_1_id'] = sheets[df].iloc[20,10]
                site_info['tool_1_desc'] = sheets[df].iloc[20,3]
                site_info['tool_2_id'] = sheets[df].iloc[21,10]
                site_info['tool_2_desc'] = sheets[df].iloc[21,3]
                site_info['ct1_id'] = sheets[df].iloc[20,10]
                site_info['ct1_cert'] = sheets[df].iloc[20,12]
                site_info['ct2_id'] = sheets[df].iloc[21,10]
                site_info['ct2_cert'] = sheets[df].iloc[21,12]
                site_info['repairTechnician'] = sheets[df].iloc[66,2]
            except:
                pass
            site_info['CELL_area'] = "C8"
            site_info['CELL_site'] = "C9"
            site_info['CELL_address'] = "C10"
            site_info['CELL_location'] = "C11"
            site_info['CELL_ModelNum'] = "C13"
            site_info['CELL_SerialNum'] = "F13"
            site_info['CELL_manufacturer'] = "C15"
            site_info['CELL_tagName'] = "C16"
            site_info['CELL_assetNum'] = "C17"
            site_info['CELL_calMinRange'] = "M13"
            site_info['CELL_calMaxRange'] = "O13"
            site_info['CELL_calUnits'] = "P13"
            site_info['CELL_outputLow'] = "M14"
            site_info['CELL_outputHigh'] = "O14"
            site_info['CELL_outputUnits'] = "P14"
            site_info['CELL_measuringMinRange'] = "M16"
            site_info['CELL_measuringMaxRange'] = "O16"
            site_info['CELL_measuringUnits'] = "P16"
            site_info['CELL_mpeValue'] = "N17"
            site_info['CELL_mpeType'] = "P17"
            site_info['CELL_tool_1_id'] = "K22"
            site_info['CELL_tool_1_desc'] = "D22"
            site_info['CELL_tool_2_id'] = "K23"
            site_info['CELL_tool_2_desc'] = "D23"
            site_info['CELL_ct1_cert'] = "M22"
            site_info['CELL_ct2_cert'] = "M23"
            site_info['CELL_repairTechnician'] = "C68"

            cp_row = 36
            cp_row_names = ['pressure','MRV','MVT','SCADA','RVO','MVO','FSREO','mpeVal','mpePercent']
            cp_row_index = [0,1,3,5,7,9,11,13,14]

            for i in range(1,6):
                
                for j in range(9):
                    try:
                        site_info[f'cp{i}_{cp_row_names[j]}'] = sheets[df].iloc[cp_row,cp_row_index[j]]
                    except:
                        pass

                cp_row += 1

            cp_row_pa = 42

            for i in range(1,6):

                for j in range(9):
                    try:
                        site_info[f'cp{i}_PA_{cp_row_names[j]}'] = sheets[df].iloc[cp_row_pa,cp_row_index[j]]
                    except:
                        pass
                cp_row_pa += 1

            sheet_list[df] = site_info
    
        file_list[file_name] = sheet_list

    return file_list

def thread():

    area_1 = os.listdir("./input_folder/Area 1 - Linear Wastewater")
    area_2 = os.listdir("./input_folder/Area 2 - Linear Water & Well")
    area_3 = os.listdir("./input_folder/Area 3 - Water Treatment (Kes, Grg, MtA, Bal, Sto)")
    area_4 = os.listdir("./input_folder/Area 4 - Water Treament (Sch, Ans, Nob, Kle)")
    area_5 = os.listdir("./input_folder/Area 5 - Wastewater Treatment (Kes, Sut, MtA, Hol)")
    area_6 = os.listdir("./input_folder/Area 6 - Wastewater Treament (Sch, Nob, Kle)")
    

    t1 = ReturnValueThread(target = read_file, args = (area_1,))
    t2 = ReturnValueThread(target = read_file, args = (area_2,))
    t3 = ReturnValueThread(target = read_file, args = (area_3,))
    t4 = ReturnValueThread(target = read_file, args = (area_4,))
    t5 = ReturnValueThread(target = read_file, args = (area_5,))
    t6 = ReturnValueThread(target = read_file, args = (area_6,))

    t1.start()
    t2.start()
    t3.start()
    t4.start()
    t5.start()
    t6.start()

    result = {}

    result_1 = t1.join()
    result_2 = t2.join()
    result_3 = t3.join()
    result_4 = t4.join()
    result_5 = t5.join()
    result_6 = t6.join()

    result.update(result_1)
    result.update(result_2)
    result.update(result_3)
    result.update(result_4)
    result.update(result_5)
    result.update(result_6)
    return result


def build_ds_report(ds_results: dict, workbook: xlsxwriter.Workbook):
    
    worksheet = workbook.add_worksheet("Sheet1")

    results_format_even = workbook.add_format({
        'align': 'left',
        'valign': 'vcenter',
        'border': 1,
        'bg_color': '#BDD7EE'
    }) 

    results_format_odd = workbook.add_format({
        'align': 'left',
        'valign': 'vcenter',
        'border': 1,
        'bg_color': '#9BC2E6'
    })

    maximo_id_format = workbook.add_format({
        'align': 'left',
        'valign': 'vcenter',
        'border': 1,
        'bg_color': '#ffc000'
    })

    title_format = workbook.add_format({
        'align': 'left',
        'valign': 'vcenter',
        'border': 1,
        'bg_color': '#ffd966'
    })

    worksheet.set_row(0, height = 20, cell_format = maximo_id_format)
    worksheet.set_row(1, height = 20, cell_format = title_format)

    ds_row_index = 2
    ds_col_index = 0

    spec = next(iter(ds_results.items()))[1]

    for key,value in spec.items():
        if 'CELL' not in key:
            text = key.upper()
            worksheet.write(1, ds_col_index, text)
            ds_col_index += 1

    ds_col_index = 0


    for sheet in ds_results.values():    
        for value in sheet.values():
            for key, v in value.items():
                if 'CELL' not in key:
                    text = key.upper()
                    worksheet.write(1, ds_col_index, text, title_format)
                    ds_col_index += 1
            break
        break
    
    ds_col_index = 0

    for sheet in ds_results.values():    
        for value in sheet.values():
            if ds_row_index % 2 == 0:
                worksheet.set_row(ds_row_index, height = 20, cell_format = results_format_even)
            else:
                worksheet.set_row(ds_row_index, height = 20, cell_format = results_format_odd)
            for key,value in value.items():
                if 'CELL' not in key:
                    try:
                        worksheet.write(ds_row_index, ds_col_index, value)
                        ds_col_index += 1
                    except:
                        ds_col_index += 1
            ds_row_index += 1
            ds_col_index = 0


    worksheet.autofit()
    workbook.close()


def main():
    settings.init()
    type = str(input("Format of input(file or folder): "))
    global input_files

    if type == 'file':
        input_files = os.listdir("./input")
        data = read_file(settings.input_files)
    elif type == 'folder':
        data = thread()

    timestamp = datetime.now().strftime("%d-%m-%y_%H-%M-%S")

    # Use the timestamp in the file name
    result = xlsxwriter.Workbook(f"./output/Report_{timestamp}.xlsx")
    build_ds_report(data, result)

if __name__ == '__main__':
    main()