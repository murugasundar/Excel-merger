import os
from python_calamine import CalamineWorkbook
import xlwings as xw
from django.shortcuts import render
import xlsxwriter
from django.shortcuts import render


def index(request):
    msg = ""

    if request.method == "POST":

        master_file  = request.POST["master_file"]
        monthly_file = request.POST["monthly_file"]
        master_sheet = request.POST["master_sheet"]
        monthly_sheet = request.POST["monthly_sheet"] 
        unique       = request.POST["unique"]

        if not os.path.exists(master_file):
            msg = "Master file not found!"

        elif not os.path.exists(monthly_file):
            msg = "Monthly file not found!"

        else:
            try:
                master_cal  = CalamineWorkbook.from_path(master_file)
                monthly_cal = CalamineWorkbook.from_path(monthly_file)

                if master_sheet not in master_cal.sheet_names:
                    msg = "Sheet '" + master_sheet + "' not found in master! Available: " + ", ".join(master_cal.sheet_names)

                elif monthly_sheet not in monthly_cal.sheet_names:
                    msg = "Sheet '" + monthly_sheet + "' not found in monthly! Available: " + ", ".join(monthly_cal.sheet_names)

                else:
                    master_rows  = list(master_cal.get_sheet_by_name(master_sheet).to_python())
                    monthly_rows = list(monthly_cal.get_sheet_by_name(monthly_sheet).to_python())

                    master_headers  = [str(h) for h in master_rows[0]]
                    monthly_headers = [str(h) for h in monthly_rows[0]]

                    if unique not in master_headers:
                        msg = "Column '" + unique + "' not found in master! Available: " + ", ".join(master_headers)

                    elif unique not in monthly_headers:
                        msg = "Column '" + unique + "' not found in monthly! Available: " + ", ".join(monthly_headers)

                    else:
                        master_col  = master_headers.index(unique)
                        monthly_col = monthly_headers.index(unique)

                        # Collect existing keys from master
                        existing_keys = set()
                        for row in master_rows[1:]:
                            if row[master_col] is not None:
                                existing_keys.add(str(row[master_col]).strip())

                        # Find new rows from monthly
                        new_rows = []
                        for row in monthly_rows[1:]:
                            key = str(row[monthly_col]).strip() if row[monthly_col] is not None else None
                            if key and key not in existing_keys:
                                new_row = []
                                for header in master_headers:
                                    if header in monthly_headers:
                                        idx = monthly_headers.index(header)
                                        new_row.append(row[idx])
                                    else:
                                        new_row.append(None)
                                new_rows.append(new_row)
                                existing_keys.add(key)

                        if new_rows:
                            # ✅ xlwings — opens real Excel, keeps all formatting
                            app = xw.App(visible=False)
                            wb  = app.books.open(master_file)
                            ws  = wb.sheets[master_sheet]

                            last_row = ws.range("A1").current_region.last_cell.row + 1

                            for i, row in enumerate(new_rows):
                                for j, val in enumerate(row):
                                    if val is not None:
                                        ws.cells(last_row + i, j + 1).value = val

                            wb.save()
                            wb.close()
                            app.quit()

                            msg = str(len(new_rows)) + " new rows added to master file!"
                        else:
                            msg = "No new rows to add."

            except PermissionError:
                msg = "Master file is open in Excel. Please close it and try again."
            except Exception as e:
                msg = "Error: " + str(e)

    return render(request, "index.html", {"msg": msg})


#

# def index(request):

#     msg = ""

#     if request.method == "POST":

#         master_path   = request.POST["master_path"]
#         monthly_path  = request.POST["monthly_path"]
#         master_sheet  = request.POST["master_sheet"]
#         monthly_sheet = request.POST["monthly_sheet"]
#         dedupe        = request.POST["dedupe"]

#         if not os.path.exists(master_path):
#             msg = "Master file not found!"

#         elif not os.path.exists(monthly_path):
#             msg = "Monthly file not found!"

#         else:
#             try:
#                 master_cal  = CalamineWorkbook.from_path(master_path)
#                 monthly_cal = CalamineWorkbook.from_path(monthly_path)

#                 if master_sheet not in master_cal.sheet_names:
#                     msg = "Sheet '" + master_sheet + "' not found in master! Available: " + ", ".join(master_cal.sheet_names)

#                 elif monthly_sheet not in monthly_cal.sheet_names:
#                     msg = "Sheet '" + monthly_sheet + "' not found in monthly! Available: " + ", ".join(monthly_cal.sheet_names)

#                 else:
#                     master_rows  = list(master_cal.get_sheet_by_name(master_sheet).to_python())
#                     monthly_rows = list(monthly_cal.get_sheet_by_name(monthly_sheet).to_python())

#                     master_headers  = [str(h) for h in master_rows[0]]
#                     monthly_headers = [str(h) for h in monthly_rows[0]]

#                     if dedupe not in master_headers:
#                         msg = "Column '" + dedupe + "' not found in master! Available: " + ", ".join(master_headers)

#                     elif dedupe not in monthly_headers:
#                         msg = "Column '" + dedupe + "' not found in monthly! Available: " + ", ".join(monthly_headers)

#                     else:
#                         master_col  = master_headers.index(dedupe)
#                         monthly_col = monthly_headers.index(dedupe)

#                         # Collect existing keys
#                         existing_keys = set()
#                         for row in master_rows[1:]:
#                             if row[master_col] is not None:
#                                 existing_keys.add(str(row[master_col]).strip())

#                         # Find new rows
#                         new_rows = []
#                         for row in monthly_rows[1:]:
#                             key = str(row[monthly_col]).strip() if row[monthly_col] is not None else None
#                             if key and key not in existing_keys:
#                                 new_row = []
#                                 for header in master_headers:
#                                     if header in monthly_headers:
#                                         idx = monthly_headers.index(header)
#                                         new_row.append(row[idx])
#                                     else:
#                                         new_row.append(None)
#                                 new_rows.append(new_row)
#                                 existing_keys.add(key)

#                         if new_rows:
#                             # ✅ Open existing file — preserves format, styles, other sheets
#                             wb = load_workbook(master_path)
#                             ws = wb[master_sheet]

#                             for row in new_rows:
#                                 ws.append(row)  # Appends after last used row

#                             wb.save(master_path)
#                             msg = str(len(new_rows)) + " new rows added to master file!"
#                         else:
#                             msg = "No new rows to add."

#             except PermissionError:
#                 msg = "Master file is open in Excel. Please close it and try again."
#             except Exception as e:
#                 msg = "Error: " + str(e)

#     return render(request, "index.html", {"msg": msg})


# def index(request):

#     msg = ""

#     if request.method == "POST":

#         master_path   = request.POST["master_path"]
#         monthly_path  = request.POST["monthly_path"]
#         master_sheet  = request.POST["master_sheet"]
#         monthly_sheet = request.POST["monthly_sheet"]
#         dedupe        = request.POST["dedupe"]

#         if not os.path.exists(master_path):
#             msg = "Master file not found!"

#         elif not os.path.exists(monthly_path):
#             msg = "Monthly file not found!"

#         else:
#             try:
#                 master_cal  = CalamineWorkbook.from_path(master_path)
#                 monthly_cal = CalamineWorkbook.from_path(monthly_path)

#                 if master_sheet not in master_cal.sheet_names:
#                     msg = "Sheet '" + master_sheet + "' not found in master! Available: " + ", ".join(master_cal.sheet_names)

#                 elif monthly_sheet not in monthly_cal.sheet_names:
#                     msg = "Sheet '" + monthly_sheet + "' not found in monthly! Available: " + ", ".join(monthly_cal.sheet_names)

#                 else:
#                     master_rows  = list(master_cal.get_sheet_by_name(master_sheet).to_python())
#                     monthly_rows = list(monthly_cal.get_sheet_by_name(monthly_sheet).to_python())

#                     master_headers  = [str(h) for h in master_rows[0]]
#                     monthly_headers = [str(h) for h in monthly_rows[0]]

#                     if dedupe not in master_headers:
#                         msg = "Column '" + dedupe + "' not found in master! Available: " + ", ".join(master_headers)

#                     elif dedupe not in monthly_headers:
#                         msg = "Column '" + dedupe + "' not found in monthly! Available: " + ", ".join(monthly_headers)

#                     else:
#                         master_col  = master_headers.index(dedupe)
#                         monthly_col = monthly_headers.index(dedupe)

#                         existing_keys = set()
#                         for row in master_rows[1:]:
#                             if row[master_col] is not None:
#                                 existing_keys.add(str(row[master_col]).strip())

#                         new_rows = []
#                         for row in monthly_rows[1:]:
#                             key = str(row[monthly_col]).strip() if row[monthly_col] is not None else None
#                             if key and key not in existing_keys:
#                                 new_row = []
#                                 for header in master_headers:
#                                     if header in monthly_headers:
#                                         idx = monthly_headers.index(header)
#                                         new_row.append(row[idx])
#                                     else:
#                                         new_row.append(None)
#                                 new_rows.append(new_row)
#                                 existing_keys.add(key)

#                         if new_rows:
#                             all_rows = master_rows[1:] + new_rows
#                             all_sheets = master_cal.sheet_names
#                             workbook = xlsxwriter.Workbook(master_path)

#                             for sheet_name in all_sheets:
#                                 worksheet = workbook.add_worksheet(sheet_name)
#                                 if sheet_name == master_sheet:
#                                     for col, header in enumerate(master_headers):
#                                         worksheet.write(0, col, header)
#                                     for row_idx, row in enumerate(all_rows, start=1):
#                                         for col_idx, val in enumerate(row):
#                                             if val is not None:
#                                                 worksheet.write(row_idx, col_idx, val)
#                                 else:
#                                     other_rows = list(master_cal.get_sheet_by_name(sheet_name).to_python())
#                                     for row_idx, row in enumerate(other_rows):
#                                         for col_idx, val in enumerate(row):
#                                             if val is not None:
#                                                 worksheet.write(row_idx, col_idx, val)

#                             workbook.close()
#                             msg = str(len(new_rows)) + " new rows added to master file!"
#                         else:
#                             msg = "No new rows to add."

#             except PermissionError:
#                 msg = "Master file is open in Excel. Please close it and try again."
#             except Exception as e:
#                 msg = "Error: " + str(e)

#     return render(request, "index.html", {"msg": msg})









# def path(request):
#     msg=""
    
#     if request.method== "GET":
#         return render (request,"index.html")
    
#     elif request.method == "POST":
#         master_file=request.POST["master_file"]
#         monthly_file=request.POST["monthly_file"]
#         master_sheet=request.POST["master_sheet"]
#         monthly_file=request.POST["monthly_sheet"]
#         unique=request.POST["unique"]
        
#         if not os.path.exists(master_file):
#             msg="master_file have no data"
#             return render (request,"index.html")
        
#         elif not os.path.exists(monthly_file):
#             msg="monthly_file have no data"
#             return render (request,"index.html")
        
#         else:
#             os.path("master_file")
#             with open (master_file,'w') as read:
            
            
        




# from django.shortcuts import render
# import os
# from python_calamine import CalamineWorkbook
# import openpyxl


# def index(request):

#     msg = ""

#     if request.method == "POST":

#         master_path   = request.POST["master_path"]
#         monthly_path  = request.POST["monthly_path"]
#         master_sheet  = request.POST["master_sheet"]
#         monthly_sheet = request.POST["monthly_sheet"]
#         dedupe        = request.POST["dedupe"]

#         if not os.path.exists(master_path):
#             msg = "Master file not found!"

#         elif not os.path.exists(monthly_path):
#             msg = "Monthly file not found!"

#         else:
#             try:
#                 # use calamine to READ (no openpyxl bug)
#                 master_cal  = CalamineWorkbook.from_path(master_path)
#                 monthly_cal = CalamineWorkbook.from_path(monthly_path)

#                 if master_sheet not in master_cal.sheet_names:
#                     msg = "Sheet '" + master_sheet + "' not found in master! Available: " + ", ".join(master_cal.sheet_names)

#                 elif monthly_sheet not in monthly_cal.sheet_names:
#                     msg = "Sheet '" + monthly_sheet + "' not found in monthly! Available: " + ", ".join(monthly_cal.sheet_names)

#                 else:
#                     master_rows  = list(master_cal.get_sheet_by_name(master_sheet).to_python())
#                     monthly_rows = list(monthly_cal.get_sheet_by_name(monthly_sheet).to_python())

#                     master_headers  = [str(h) for h in master_rows[0]]
#                     monthly_headers = [str(h) for h in monthly_rows[0]]

#                     if dedupe not in master_headers:
#                         msg = "Column '" + dedupe + "' not found in master! Available: " + ", ".join(master_headers)

#                     elif dedupe not in monthly_headers:
#                         msg = "Column '" + dedupe + "' not found in monthly! Available: " + ", ".join(monthly_headers)

#                     else:
#                         master_col  = master_headers.index(dedupe)
#                         monthly_col = monthly_headers.index(dedupe)

#                         # collect existing keys
#                         existing_keys = set()
#                         for row in master_rows[1:]:
#                             if row[master_col] is not None:
#                                 existing_keys.add(str(row[master_col]).strip())

#                         # find new rows
#                         new_rows = []
#                         for row in monthly_rows[1:]:
#                             key = str(row[monthly_col]).strip() if row[monthly_col] is not None else None
#                             if key and key not in existing_keys:
#                                 new_row = []
#                                 for header in master_headers:
#                                     if header in monthly_headers:
#                                         idx = monthly_headers.index(header)
#                                         new_row.append(row[idx])
#                                     else:
#                                         new_row.append(None)
#                                 new_rows.append(new_row)
#                                 existing_keys.add(key)

#                         if new_rows:
#                             # use openpyxl ONLY for writing
#                             wb = openpyxl.load_workbook(master_path)
#                             ws = wb[master_sheet]
#                             for row in new_rows:
#                                 ws.append(row)
#                             wb.save(master_path)
#                             msg = str(len(new_rows)) + " new rows added to master file!"
#                         else:
#                             msg = "No new rows to add."

#             except PermissionError:
#                 msg = "Master file is open in Excel. Please close it and try again."
#             except Exception as e:
#                 msg = "Error: " + str(e)

#     return render(request, "index.html", {"msg": msg})



# from django.shortcuts import render
# import pandas as pd
# import os


# def index(request):

#     msg = ""

#     if request.method == "POST":

#         master_path   = request.POST["master_path"]
#         monthly_path  = request.POST["monthly_path"]
#         master_sheet  = request.POST["master_sheet"]
#         monthly_sheet = request.POST["monthly_sheet"]
#         dedupe        = request.POST["dedupe"]

#         if not os.path.exists(master_path):
#             msg = "Master file not found!"

#         elif not os.path.exists(monthly_path):
#             msg = "Monthly file not found!"

#         else:
#             try:
#                 master_df  = pd.read_excel(master_path,  sheet_name=master_sheet)
#                 monthly_df = pd.read_excel(monthly_path, sheet_name=monthly_sheet)

#                 if dedupe not in master_df.columns:
#                     msg = "Column '" + dedupe + "' not found in master! Available: " + ", ".join(master_df.columns)

#                 elif dedupe not in monthly_df.columns:
#                     msg = "Column '" + dedupe + "' not found in monthly! Available: " + ", ".join(monthly_df.columns)

#                 else:
#                     # get existing keys from master
#                     existing_keys = set(master_df[dedupe].astype(str).str.strip())

#                     # filter only new rows from monthly
#                     monthly_df[dedupe] = monthly_df[dedupe].astype(str).str.strip()
#                     new_rows = monthly_df[~monthly_df[dedupe].isin(existing_keys)]

#                     if len(new_rows) > 0:
#                         # keep only columns that exist in master
#                         common_cols = [c for c in master_df.columns if c in new_rows.columns]
#                         new_rows = new_rows[common_cols]

#                         merged = pd.concat([master_df, new_rows], ignore_index=True)

#                         with pd.ExcelWriter(master_path, engine="openpyxl", mode="a",
#                                             if_sheet_exists="replace") as writer:
#                             merged.to_excel(writer, sheet_name=master_sheet, index=False)

#                         msg = str(len(new_rows)) + " new rows added to master file!"
#                     else:
#                         msg = "No new rows to add."

#             except PermissionError:
#                 msg = "Master file is open in Excel. Please close it and try again."

#             except Exception as e:
#                 msg = "Error: " + str(e)

#     return render(request, "index.html", {"msg": msg})



# from django.shortcuts import render
# import openpyxl
# import os


# def index(request):

#     msg = ""

#     if request.method == "POST":

#         # get values from form
#         master_path   = request.POST["master_path"]
#         monthly_path  = request.POST["monthly_path"]
#         master_sheet  = request.POST["master_sheet"]
#         monthly_sheet = request.POST["monthly_sheet"]
#         dedupe        = request.POST["dedupe"]

#         # check if files exist
#         if not os.path.exists(master_path):
#             msg = "Master file not found!"

#         elif not os.path.exists(monthly_path):
#             msg = "Monthly file not found!"

#         else:

#             # open both files
#             master_wb  = openpyxl.load_workbook(master_path)
#             monthly_wb = openpyxl.load_workbook(monthly_path)

#             # check sheet names exist
#             if master_sheet not in master_wb.sheetnames:
#                 msg = "Sheet '" + master_sheet + "' not found in master! Available: " + ", ".join(master_wb.sheetnames)

#             elif monthly_sheet not in monthly_wb.sheetnames:
#                 msg = "Sheet '" + monthly_sheet + "' not found in monthly! Available: " + ", ".join(monthly_wb.sheetnames)

#             else:

#                 # get the selected sheets
#                 master_ws  = master_wb[master_sheet]
#                 monthly_ws = monthly_wb[monthly_sheet]

#                 # get header row from both sheets
#                 master_headers  = [cell.value for cell in master_ws[1]]
#                 monthly_headers = [cell.value for cell in monthly_ws[1]]

#                 # check dedupe column exists
#                 if dedupe not in master_headers:
#                     msg = "Column " + dedupe + " not found in master file!"

#                 elif dedupe not in monthly_headers:
#                     msg = "Column " + dedupe + " not found in monthly file!"

#                 else:

#                     # find column index of dedupe in both sheets
#                     master_col  = master_headers.index(dedupe)
#                     monthly_col = monthly_headers.index(dedupe)

#                     # collect all existing keys from master
#                     existing_keys = set()
#                     for row in master_ws.iter_rows(min_row=2, values_only=True):
#                         if row[master_col] is not None:
#                             existing_keys.add(str(row[master_col]).strip())

#                     # add new rows from monthly to master
#                     added = 0
#                     for row in monthly_ws.iter_rows(min_row=2, values_only=True):

#                         # get key value of this row
#                         key = str(row[monthly_col]).strip() if row[monthly_col] is not None else None

#                         # if key not in master then add this row
#                         if key and key not in existing_keys:

#                             new_row = []
#                             for header in master_headers:
#                                 if header in monthly_headers:
#                                     idx = monthly_headers.index(header)
#                                     new_row.append(row[idx])
#                                 else:
#                                     new_row.append(None)

#                             master_ws.append(new_row)
#                             existing_keys.add(key)
#                             added += 1

#                     # save directly to master file
#                     master_wb.save(master_path)

#                     msg = str(added) + " new rows added to master file!"

#     return render(request, "index.html", {"msg": msg})


# from django.shortcuts import render
# from django.http import HttpResponse
# import openpyxl
# import xlrd
# import tempfile
# import os
# import io


# def save_temp(uploaded_file):
#     suffix = os.path.splitext(uploaded_file.name)[1]
#     tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
#     for chunk in uploaded_file.chunks():
#         tmp.write(chunk)
#     tmp.close()
#     return tmp.name


# def convert_xls_to_xlsx(path):
#     xls_wb = xlrd.open_workbook(path)
#     xls_ws = xls_wb.sheet_by_index(0)
#     new_wb = openpyxl.Workbook()
#     new_ws = new_wb.active
#     for row in range(xls_ws.nrows):
#         new_ws.append(xls_ws.row_values(row))
#     new_path = path + ".xlsx"
#     new_wb.save(new_path)
#     return new_path


# def index(request):
#     step = request.POST.get("step", "1")

#     # ── STEP 1 — receive master path + monthly file, show sheet selector ───────
#     if request.method == "POST" and step == "1":

#         master_path  = request.POST.get("master_path", "").strip()
#         monthly_file = request.FILES.get("monthly")

#         if not master_path:
#             return render(request, "index.html", {
#                 "msg": "Please enter the master file path.", "step": "1"
#             })

#         if not os.path.exists(master_path):
#             return render(request, "index.html", {
#                 "msg": f"Master file not found at: {master_path}", "step": "1"
#             })

#         if not master_path.lower().endswith((".xlsx", ".xls")):
#             return render(request, "index.html", {
#                 "msg": "Master file must be an Excel file (.xlsx or .xls)", "step": "1"
#             })

#         if not monthly_file:
#             return render(request, "index.html", {
#                 "msg": "Please upload the monthly file.", "step": "1"
#             })

#         # save monthly file to temp
#         monthly_path = save_temp(monthly_file)
#         if monthly_file.name.lower().endswith(".xls") and not monthly_file.name.lower().endswith(".xlsx"):
#             old = monthly_path
#             monthly_path = convert_xls_to_xlsx(monthly_path)
#             os.unlink(old)

#         # if master is .xls convert to temp xlsx for openpyxl to read
#         working_master   = master_path
#         master_converted = False
#         if master_path.lower().endswith(".xls") and not master_path.lower().endswith(".xlsx"):
#             working_master   = convert_xls_to_xlsx(master_path)
#             master_converted = True

#         request.session["master_path"]      = master_path
#         request.session["working_master"]   = working_master
#         request.session["master_converted"] = master_converted
#         request.session["monthly_path"]     = monthly_path

#         master_wb  = openpyxl.load_workbook(working_master)
#         monthly_wb = openpyxl.load_workbook(monthly_path)

#         return render(request, "index.html", {
#             "step"          : "2",
#             "master_path"   : master_path,
#             "master_sheets" : master_wb.sheetnames,
#             "monthly_sheets": monthly_wb.sheetnames,
#         })

#     # ── STEP 2 — merge and save directly to master path ───────────────────────
#     if request.method == "POST" and step == "2":

#         master_path      = request.session.get("master_path")
#         working_master   = request.session.get("working_master")
#         master_converted = request.session.get("master_converted", False)
#         monthly_path     = request.session.get("monthly_path")

#         master_sheet  = request.POST.get("master_sheet")
#         monthly_sheet = request.POST.get("monthly_sheet")
#         dedupe        = request.POST.get("dedupe", "").strip()

#         if not master_path or not os.path.exists(master_path):
#             return render(request, "index.html", {
#                 "msg": "Session expired or master file moved. Please start again.",
#                 "step": "1"
#             })

#         if not monthly_path or not os.path.exists(monthly_path):
#             return render(request, "index.html", {
#                 "msg": "Session expired. Please start again.",
#                 "step": "1"
#             })

#         try:
#             master_wb  = openpyxl.load_workbook(working_master)
#             monthly_wb = openpyxl.load_workbook(monthly_path)

#             master_ws  = master_wb[master_sheet]
#             monthly_ws = monthly_wb[monthly_sheet]

#             master_headers  = [cell.value for cell in master_ws[1]]
#             monthly_headers = [cell.value for cell in monthly_ws[1]]

#             if dedupe not in master_headers:
#                 return render(request, "index.html", {
#                     "msg" : f"Column '{dedupe}' not found in master. Available: {', '.join(str(h) for h in master_headers if h)}",
#                     "step": "1"
#                 })

#             if dedupe not in monthly_headers:
#                 return render(request, "index.html", {
#                     "msg" : f"Column '{dedupe}' not found in monthly. Available: {', '.join(str(h) for h in monthly_headers if h)}",
#                     "step": "1"
#                 })

#             col_master  = master_headers.index(dedupe)
#             col_monthly = monthly_headers.index(dedupe)

#             # collect existing keys
#             existing = set()
#             for row in master_ws.iter_rows(min_row=2, values_only=True):
#                 if row[col_master] is not None:
#                     existing.add(str(row[col_master]).strip())

#             added           = 0
#             missing_columns = set()

#             # append only new rows
#             for row in monthly_ws.iter_rows(min_row=2, values_only=True):
#                 key = str(row[col_monthly]).strip() if row[col_monthly] is not None else None
#                 if key and key not in existing:
#                     new_row = []
#                     for header in master_headers:
#                         if header in monthly_headers:
#                             idx = monthly_headers.index(header)
#                             new_row.append(row[idx])
#                         else:
#                             new_row.append(None)
#                             if header:
#                                 missing_columns.add(str(header))
#                     master_ws.append(new_row)
#                     existing.add(key)
#                     added += 1

#             # ── save directly back to the original master file ─────────────────
#             save_path = master_path
#             if save_path.lower().endswith(".xls") and not save_path.lower().endswith(".xlsx"):
#                 save_path = save_path + "x"  # .xls → .xlsx

#             master_wb.save(save_path)

#             msg = f"✅ {added} new rows added directly into: {save_path}"
#             if missing_columns:
#                 msg += f" | Missing columns (left blank): {', '.join(sorted(missing_columns))}"

#         except PermissionError:
#             msg = "❌ Master file is open in Excel. Please close it first and try again."

#         except Exception as e:
#             msg = f"❌ Error: {str(e)}"

#         finally:
#             _cleanup(monthly_path)
#             if master_converted and working_master != master_path:
#                 _cleanup(working_master)
#             request.session.flush()

#         return render(request, "index.html", {"msg": msg, "step": "1"})

#     # GET — show blank form
#     return render(request, "index.html", {"step": "1"})


# def _cleanup(*paths):
#     for p in paths:
#         if p and os.path.exists(p):
#             try:
#                 os.unlink(p)
#             except OSError:
#                 pass