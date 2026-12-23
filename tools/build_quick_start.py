# Builds docs/Quick start.pdf (two pages). Numbers on page 2 come from examples/Decision example.xlsx.
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.colors import HexColor
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.utils import simpleSplit
from pathlib import Path
import openpyxl
for n,f in [('r','segoeui'),('b','segoeuib'),('s','seguisb')]:
 pdfmetrics.registerFont(TTFont(n,'C:/Windows/Fonts/'+f+'.ttf'))
root=Path(__file__).resolve().parent.parent
file=str(root/'docs'/'Quick start.pdf')
c=Canvas(file,pagesize=(612,792))
c.setTitle('ILLSim 0.9.1 | Quick start')
c.setAuthor('ILLSim')
navy='#122F4B';ink='#203E55';teal='#007870';gray='#486373';fog='#E8F4F2';orange='#BC4A2F'
def rect(x,y,w,h,col):
 c.setFillColor(HexColor(col));c.rect(x,792-y-h,w,h,fill=1,stroke=0)
def txt(x,y,t,sz=11,font='r',col=ink,align='l'):
 c.setFont(font,sz);c.setFillColor(HexColor(col));getattr(c,{'l':'drawString','r':'drawRightString','c':'drawCentredString'}[align])(x,792-y,t)
def para(x,y,t,w=510,sz=11,lh=15,color=ink):
 lines=simpleSplit(t,'r',sz,w)
 for line in lines:
  txt(x,y,line,sz,'r',color);y+=lh
 return y
def page(n,title,sub):
 rect(0,0,612,7,teal)
 c.drawImage(str(root/'assets'/'logo-512.png'),44,792-64,31,31,mask='auto')
 txt(84,55,'ILLSim',17,'b',navy)
 txt(568,53,'EXCEL FOR WINDOWS    /    0.9.1',9,'s',teal,'r')
 txt(44,105,title,28,'b',navy)
 para(44,131,sub,520,12,17)
 rect(44,743,524,1,'#CCDCDF')
 txt(44,763,'ILLSim    /    Quick start',9,'s',gray)
 txt(567,763,f'{n}    /    2',9,'s',teal,'r')
def step(i,y,title,t):
 rect(44,y-17,26,25,teal);txt(57,y+1,str(i),11,'b','#FFFFFF','c')
 txt(83,y,title,14,'b',navy)
 end=para(83,y+21,t,481,11,15)
 assert end<y+84,(title,end-y)
page(1,'Run your first simulation','Use the prepared launch model to see how uncertainty in sales, price and unit cost affects profit. You can try the dashboard even without installing the add-in.')
step(1,191,'Open ILLSim.xlam','Extract the ZIP first. Open the add-in in desktop Excel for a single session. If an older copy is loaded, see Start here.html for update instructions. Follow your organization’s macro policy.')
step(2,285,'Choose Try Example, then Quick Run','On the ILLSim tab, Try Example creates a fresh launch plan. Quick Run recalculates it 1,000 times. To reproduce the numbers on page 2, use simple sampling and fixed seed 12345 in Settings.')
step(3,379,'Set a target on Summary','Enter 0 in P5, on the Profit row. Q5 shows the share of valid trials at or below zero. R5 shows the share above zero. S5 is the average amount above the target among those higher outcomes.')
step(4,473,'Choose Dashboard with the Profit row selected','Edit the gold cell A5 to try a new threshold. Input averages and probabilities update together. Range Explorer, next to Dashboard, gives the chance of landing between two limits. In manual calculation mode, press F9 after editing.')
step(5,567,'Compare another plan','On Summary, select Profit and choose Save Scenario. Keep the comparison open. Change fixed costs in Launch plan B8 to 40,000. Run again, set P5 to 0 and save the second scenario. Save the comparison workbook in Excel.')
rect(44,651,524,73,fog)
txt(57,672,'For your own workbook',12,'b',teal)
para(57,691,'Choose a typed number and click Add Input. Select a formula that uses it and click Add Output. Use Manager to review the setup. Run a quick test and check Errors before relying on the results.',492,10.5,14)
c.showPage()
page(2,'What changes the decision?','With fixed costs of $35,000, the base case earns $5,800. In the example run, 442 of 1,000 outcomes fall below zero. No trial lands exactly at break-even.')
book=openpyxl.load_workbook(root/'examples'/'Decision example.xlsx',read_only=True)
data=[r[0] for r in book['Trials'].iter_rows(min_row=2,values_only=True)]
rect(44,172,524,180,'#F2F6F9')
txt(57,194,'Profit across 1,000 trials',12,'b',navy)
txt(548,193,'Each bar covers $2,000',9,'r',gray,'r')
bins=[0]*32
for v in data:bins[int((v+24000)//2000)]+=1
assert sum(bins[:12])==442
for i,b in enumerate(bins):
 h=95*b/max(bins);rect(66+i*15,317-h,13,h,orange if i<12 else teal)
rect(245,210,1,110,navy)
for i in [2,12,22,32]:
 txt(65+15*i,335,{-1:''}.get(i,['-$20k','$0','$20k','$40k'][[2,12,22,32].index(i)]),9,'s',gray,'c')
txt(233,219,'Loss',9,'b',orange,'r')
txt(257,219,'Profit',9,'b',teal)
txt(44,385,'A $5,000 change in fixed costs',16,'b',navy)
for j,values in enumerate([['Fixed costs','Base case','Mean profit','Chance of loss'],['$35,000','$5,800','$2,621','44.2%'],['$40,000','$800','-$2,379','59.8%']]):
 y=399+j*27
 rect(44,y,524,26,[navy,'#F1F6F7',fog][j])
 for k,(x,v) in enumerate(zip([56,282,412,553],values)):
  txt(x,y+17,v,10.5,'s' if j==0 or k==0 else 'r','#FFFFFF' if not j else ink,'l' if not k else 'r')
para(44,501,'At $40,000, the base case still shows a profit. The simulated average turns negative. Both scenarios use the same trial draws, so every outcome changes by exactly $5,000.',520)
txt(44,554,'Where to look next',16,'b',navy)
para(44,578,'In Decision example.xlsx, the lower group sells about 1,056 units on average. The profitable group sells about 1,300. Investigate the demand forecast first. This comparison shows association and cannot establish causation.',522)
para(44,640,'The bottom chart tracks the cumulative mean. A flat line can still hide uncertainty in rare outcomes. Repeat the run with different seeds and check whether your decision changes.',522)
rect(44,684,524,40,fog)
txt(55,701,'Have historical observations?',10.5,'b',teal)
txt(55,716,'Select one column and choose Profile & Fit. Review the range, median and candidate distributions.',10,'r',ink)
c.showPage();c.save()
