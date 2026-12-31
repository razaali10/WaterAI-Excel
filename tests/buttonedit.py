import win32com.client as com,sys
x=com.GetActiveObject('Excel.Application')
w=x.Workbooks('Buttons14.xlsx')
s=w.Sheets('Pipes')
assert s.Range('A2').Text=='10'
s.Activate()
print(s.Range('E2').Text)
s.Range('E2').Value2=float(sys.argv[1])
print(s.Range('E2').Text)
