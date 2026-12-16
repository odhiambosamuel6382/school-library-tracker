import openpyxl

wb=openpyxl.load_workbook("data.xlsx")
ws=wb.active

print("===SCHOOL LIBRARY TRACKER V2===")
print("1.view Tasks")
print("2.Add Tasks")
print("3.Marks Task as Done")
print("4.Show progress")

choice=input("Choose 1-4: ")

if choice =="1":
    for row in ws.iter_rows(min_row=1,values_only=True):
        print(row)

elif choice == "2":
    task=input("Enter new task name: ")
    status=input("Status (Not Started / In progress/Done):")
    new_row=ws.max_row +1
    ws.cell(row=new_row,column=1,value=new_row-1)
    ws.cell(row=new_row,column=2,value=task)
    ws.cell(row=new_row,column=7,value=status)
    wb.save("data.xlsx")
    print(f"Added:{task}")

elif choice =="3":
    task_num=int(input("Enter task number to mark as Done:"))
    ws.cell(row=task_num+1,column=7,value="Done")
    ws.cell(row=task_num+1,column=9,value=1)
    wb.save("data.xlsx")
    print(f"Task {task_num}marked as Done!")

elif choice =="4":
    total =0
    done =0
    for row in ws.iter_rows(min_row=2,values_only=True):
        total += 1
        if row[6] =="Done":
            done +=1
    print("Total:",total,"Done:",done,"Progress:",done/total*100,"%")


