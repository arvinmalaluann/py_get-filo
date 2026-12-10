from tkinter import Tk, filedialog
import csv
import shutil
import xlrd
import xlwt
from xlutils.copy import copy
from datetime import datetime
from openpyxl import Workbook
import os

root = Tk()
root.withdraw()
ho_list = ["Fire Exit 2 (11th Floor)","NEW MAIN 11th Floor"]
exclude_pl_list = ["Data Center Device","Telco 11th Floor","Fire Exit 2 (11th Floor)","NEW MAIN 11th Floor"]
ho_arr = []
pl_arr = []
pl_arr_in = []
pl_arr_out = []
ex_arr = []
process_tas = []
process_tas_ho = []
created_tas_pl = []
added_pl_in = []
added_pl_out = []
uid_arr = []
ho_arr_list = []
added_ho = []
start_date = ""
end_date = ""

test = Workbook()
test_sheet = test.active
test_sheet['A1'] = 'Old'
test_sheet['B1'] = 'New'
test_sheet['C1'] = 'Category'
test_sheet['D1'] = 'Is Added'
test_counter = 1

file_path = filedialog.askopenfilename(
    title="Please select a CSV file",
    filetypes=[("CSV Files", "*.csv")]
)

if file_path:
    shutil.copy2(file_path,f"C:\\Users\\yqbhe\\Downloads\\Programming Projects\\HR Console FILO\\RequestLogs\\{os.path.basename(file_path)}")

    with open('C:\\Users\\yqbhe\\Downloads\\Programming Projects\\HR Console FILO\\Templates\\uid.csv', newline='') as csvfile:
        spamreader = csv.reader(csvfile, delimiter=',', quotechar='|')
        header = next(spamreader, None)  
        for row in spamreader:
            row = [value.replace('="', '').replace('"', '').strip() for value in row]
            uid_arr.append({
                "old": row[0],
                "new": row[1],
                "shifter": row[2]
            })
            
    uid_table = {item["old"]: item for item in uid_arr}

    with open(file_path, mode="r", encoding="cp1252", newline='') as csvfile:
        spamreader = csv.reader(csvfile, delimiter=',', quotechar='|')
        header = next(spamreader, None)  
        for row in spamreader:
            row = [value.replace('="', '').replace('"', '').strip()for value in row]

            if not start_date:
                start_date = str(datetime.strptime(row[1].split(' ')[0], '%m/%d/%Y').strftime("%#m/%#d/%Y")).split(' ')[0]
                end_date = str(datetime.strptime(row[1].split(' ')[0], '%m/%d/%Y').strftime("%#m/%#d/%Y")).split(' ')[0]

            temp_date = datetime.strptime(row[1].split(' ')[0], '%m/%d/%Y')
            temp_current_start = datetime.strptime(start_date, '%m/%d/%Y')
            temp_current_end = datetime.strptime(end_date, '%m/%d/%Y')

            start_date = str(temp_date.strftime("%#m/%#d/%Y")).split(' ')[0] if temp_date < temp_current_start else start_date
            end_date = str(temp_date.strftime("%#m/%#d/%Y")).split(' ')[0] if temp_date > temp_current_end else end_date
            
            if row[9] == "Success":
                if row[7] in ho_list:
                    ho_arr.append(row)
                elif not(row[7] in exclude_pl_list):
                    pl_arr.append(row)
                else:
                    ex_arr.append(row)
            else:
                ex_arr.append(row)


    filename = f"{start_date}_to_{end_date}.xls".replace("/","")
    main_filepath = f"C:\\Users\\yqbhe\\Downloads\\Programming Projects\\HR Console FILO\\ProcessedLogs\\{filename}"

    shutil.copy("C:\\Users\\yqbhe\\Downloads\\Programming Projects\\HR Console FILO\\Templates\\template.xls", main_filepath)
    rb = xlrd.open_workbook(main_filepath, formatting_info=True)
    read_sheet = rb.sheet_by_index(0)
    next_row = read_sheet.nrows 
    wb = copy(rb)
    sheet = wb.get_sheet(0)
    alert_style = xlwt.easyxf(
        'pattern: pattern solid, fore_colour yellow; '
        'alignment: horiz center, vert center;'
    )
    normal_style = xlwt.easyxf('alignment: horiz center, vert center;')

    for row in pl_arr[::-1]:
        new_lookup = uid_table.get(str(int(row[2])))
        does_exist = not(not new_lookup)
        parsed_time = datetime.strptime(f"{row[1].split(" ")[1]} {row[1].split(" ")[2]}", "%I:%M:%S %p")
        military_time = parsed_time.strftime("%H:%M")
        # print(f"{row[1].split(' ')[0]} {datetime.strptime(row[1].split(' ')[0], '%m/%d/%Y') > datetime.strptime('11/30/2026', '%m/%d/%Y')}")

        if row[7].endswith("IN") and does_exist:
            if (military_time > "11:00" and new_lookup["shifter"] == "TRUE") or military_time < "11:00":
                test_sheet.cell(row=test_counter, column=1).value = row[2]
                test_sheet.cell(row=test_counter, column=2).value = new_lookup["new"]
                test_sheet.cell(row=test_counter, column=3).value = "Under IN"
                test_sheet.cell(row=test_counter, column=4).value = "Added"
                test_counter = test_counter + 1

                pl_arr_in.append(
                    {
                        "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                        "date": row[1].split(" ")[0],
                        "time": f"{row[1].split(" ")[1]} {row[1].split(" ")[2]}",
                        "pernr": row[2]
                    }
                )
                if not(f"{row[1].split(" ")[0].replace("/","")}{row[2]}" in created_tas_pl):
                    created_tas_pl.append(f"{row[1].split(" ")[0].replace("/","")}{row[2]}")
                    process_tas.append({
                        "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                        "pernr": row[2],
                        "emptyone": "",
                        "emptytwo": "",
                        "datein": row[1].split(" ")[0],
                        "timein": "00:00",
                        "dateout": row[1].split(" ")[0],
                        "timeout": "00:00"
                    })
        elif row[7].endswith("OUT") and does_exist:
            test_sheet.cell(row=test_counter, column=1).value = row[2]
            test_sheet.cell(row=test_counter, column=2).value = new_lookup["new"]
            test_sheet.cell(row=test_counter, column=3).value = "Under OUT"
            test_sheet.cell(row=test_counter, column=4).value = "Added"
            test_counter = test_counter + 1

            if (military_time < "11:00" and new_lookup["shifter"] == "TRUE") or military_time > "11:00":
                pl_arr_out.append(
                        {
                            "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                            "date": row[1].split(" ")[0],
                            "time": f"{row[1].split(" ")[1]} {row[1].split(" ")[2]}",
                            "pernr": row[2]
                        }
                    )
                if not(f"{row[1].split(" ")[0].replace("/","")}{row[2]}" in created_tas_pl):
                    created_tas_pl.append(f"{row[1].split(" ")[0].replace("/","")}{row[2]}")
                    process_tas.append({
                        "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                        "pernr": row[2],
                        "emptyone": "",
                        "emptytwo": "",
                        "datein": row[1].split(" ")[0],
                        "timein": "00:00",
                        "dateout": row[1].split(" ")[0],
                        "timeout": "00:00"
                    })
        else:
            test_sheet.cell(row=test_counter, column=1).value = row[2]
            test_sheet.cell(row=test_counter, column=2).value = does_exist
            test_sheet.cell(row=test_counter, column=3).value = "Under ELSE"
            test_sheet.cell(row=test_counter, column=4).value = "Not Added"
            test_counter = test_counter + 1

    lookup_table = {item["id"]: item for item in process_tas}

    for row in pl_arr_in:
        if not(row["id"] in added_pl_in):
            parsed_time = datetime.strptime(row["time"], "%I:%M:%S %p")
            military_time = parsed_time.strftime("%H:%M")

            get_data = lookup_table.get(row["id"])
            get_data["timein"] = military_time
            added_pl_in.append(row["id"])

    for row in pl_arr_out:
            parsed_time = datetime.strptime(row["time"], "%I:%M:%S %p")
            military_time = parsed_time.strftime("%H:%M")
            get_data = lookup_table.get(row["id"])
            get_data["timeout"] = military_time
            added_pl_in.append(row["id"])

    for row in process_tas:
        new_lookup = uid_table.get(str(int(row["pernr"])))

        if not(not new_lookup):
            # sheet.write(next_row, 0, row["pernr"])
            sheet.write(next_row, 0, new_lookup["new"], normal_style)
            sheet.write(next_row, 3, row["datein"], normal_style)
            sheet.write(next_row, 4, row["timein"], normal_style)
            sheet.write(next_row, 5, row["dateout"], normal_style)
            sheet.write(next_row, 6, row["timeout"], normal_style)
            next_row = next_row + 1

    for row in ho_arr[::-1]:
        ho_arr_list.append(
            {
                "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                "date": row[1].split(" ")[0],
                "time": f"{row[1].split(" ")[1]} {row[1].split(" ")[2]}",
                "pernr": row[2]
            }
        )
        
        if not(f"{row[1].split(" ")[0].replace("/","")}{row[2]}" in created_tas_pl):
            created_tas_pl.append(f"{row[1].split(" ")[0].replace("/","")}{row[2]}")
            process_tas_ho.append({
                "id": f"{row[1].split(" ")[0].replace("/","")}{row[2]}",
                "pernr": row[2],
                "emptyone": "",
                "emptytwo": "",
                "datein": row[1].split(" ")[0],
                "timein": "00:00",
                "dateout": row[1].split(" ")[0],
                "timeout": "00:00"
            })

    lookup_table_ho = {item["id"]: item for item in process_tas_ho}

    for row in ho_arr_list:
        parsed_time = datetime.strptime(row["time"], "%I:%M:%S %p")
        military_time = parsed_time.strftime("%H:%M")
        get_data = lookup_table_ho.get(row["id"])

        if row["id"] in added_ho:
            get_data["timeout"] = military_time
        else:
            added_ho.append(row["id"])
            get_data["timein"] = military_time
        
        added_pl_in.append(row["id"])

    for row in process_tas_ho:
        new_lookup = uid_table.get(str(int(row["pernr"])))

        if not(not new_lookup):
            # sheet.write(next_row, 0, row["pernr"])
            sheet.write(next_row, 0, new_lookup["new"], alert_style)
            sheet.write(next_row, 1, "", alert_style)
            sheet.write(next_row, 2, "", alert_style)
            sheet.write(next_row, 3, row["datein"], alert_style)
            sheet.write(next_row, 4, row["timein"], alert_style)
            sheet.write(next_row, 5, row["dateout"], alert_style)
            sheet.write(next_row, 6, row["timeout"], alert_style)
            next_row = next_row + 1

    wb.save(main_filepath)
    test.save(f"C:\\Users\\yqbhe\\Downloads\\Programming Projects\\HR Console FILO\\FilteredLogs\\{f"{start_date}_to_{end_date}.xlsx".replace("/","")}")

else:
    print("No file selected.")