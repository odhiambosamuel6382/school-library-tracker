import openpyxl

filename="data.xlsx"
print(f"Reading:{filename}")

wb=openpyxl.load_workbook(filename)
ws=wb.active

total=0
done=0
in_progress=0
total_progress=0

for row in ws.iter_rows(min_row=2,max_row=9):
    progress_cell=row[8] #Column | = progress
    status_cell =row[6] #Column G=Status

    progress=progress_cell.value
    if progress is None:
        progress=0
    
    if progress ==1 or progress==100:
        status_cell.value="Done"
        done+=1
    elif progress==0:    
        status_cell.value="Not Started"
    else:
        status_cell.value="In progress"
        in_progress +=1

    total +=1
    total_progress+=progress if progress <=1 else progress/100
    print(f"{row[0].value}.{row[1].value} | {status_cell.value}|{progress}")
overall=round((total_progress/total)*100,1)

print(f"\nTotal Tasks:{total}")
print(f"Done:{done}")
print(f"In Progress:{in_progress}")
print(f"Overall Progress:{overall}%")

wb.save("tracker_update.xlsx")
print("Saved as tracker_updated.xlsx")

