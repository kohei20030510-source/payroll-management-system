from pathlib import Path
from payroll import calculate,export_excel
p=Path(__file__).resolve().parent
s=p/'sample'
r=calculate(s/'seats.csv',s/'punches.csv',s/'rates.csv','2026-12','DEMO','2026-12-09',100,s/'contracts.csv',s/'manual.csv')
export_excel(r,p/'sample_result.xlsx')
for row in r['monthly']:print(row['講師名'],row['支給額（暫定）'])
print('要確認:',len(r['warnings']),'件')
