import openpyxl
import matplotlib.pyplot as plt

wb=openpyxl.load_workbook("data.xlsx")
ws=wb.active

tasks=[]
progress=[]

for row in ws.iter_rows(min_row=2,max_row=9,values_only=True):
    tasks.append(row[1][:20])
    p=row[8]if row[8]else 0
    progress.append(p*100 if p <=1 else p)
plt.figure(figsize=(10,5))
plt.barh(tasks,progress,color='#2E86DE')
plt.xlabel('Progress %')
plt.title('School Library Project-Progress Dashboard')
plt.xlim(0,100)
for i,v in enumerate(progress):
    plt.text(v+1,i,f"{int(v)}%")
plt.tight_layout()
plt.show()

