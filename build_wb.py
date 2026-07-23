# -*- coding: utf-8 -*-
import sys
from ooxml import (Workbook, Sheet, pie_chart, bar_chart, drawing_xml,
                   col_letter)

wb = Workbook()
ST = wb.styles

# ---- colors (ARGB) ----
BLACK="FF000000"; NAVY="FF1F4E78"; HEADER="FF2E75B6"; LIGHT="FFDDEBF7"
YELLOW="FFFFF2CC"; GREENF="FFE2EFDA"; ORANGE="FFFCE4D6"; WHITE="FFFFFFFF"
BLUE="FF0000FF"; GREEN="FF008000"; GREY="FF808080"; BLUEHD="FFD9E1F2"
G1="FF548235"; G2="FF7F6000"; G3="FF833C00"

# ---- number formats ----
CUR  = '#,##0.00" ر.س";[Red]-#,##0.00" ر.س";"-"'
CUR0 = '#,##0" ر.س";[Red]-#,##0" ر.س";"-"'
PCT  = '0.0%'
NUM  = '#,##0.00'
MULT = '0.00"x"'

def cell(sh, coord, value=None, *, formula=None, is_str=False, cached=None,
         bold=False, size=11, color=BLACK, fill=None, fmt=None,
         align="center", bd=True, wrap=False):
    s = ST.register(size=size, bold=bold, color=color, fill=fill,
                    border=bd, numfmt=fmt, align=align, wrap=wrap)
    if formula is not None:
        sh.formula(coord, formula, cached, s, is_str=is_str)
    elif value is None:
        sh.blank(coord, s)
    elif isinstance(value, str):
        sh.text(coord, value, s)
    else:
        sh.num(coord, value, s)

def title(sh, text, span, row=1, sub=None):
    end = col_letter(span)
    sh.merge(f"A{row}:{end}{row}")
    cell(sh, f"A{row}", text, bold=True, size=16, color=WHITE, fill=NAVY, bd=False)
    sh.rowh[row] = 26
    if sub:
        sh.merge(f"A{row+1}:{end}{row+1}")
        cell(sh, f"A{row+1}", sub, size=10, color=WHITE, fill=HEADER, wrap=True, bd=False)
        sh.rowh[row+1] = 30

def header_row(sh, row, headers, fill=HEADER):
    for i, h in enumerate(headers):
        cell(sh, f"{col_letter(i+1)}{row}", h, bold=True, color=WHITE, fill=fill, wrap=True)
    sh.rowh[row] = 26

def setcols(sh, widths):
    for cl, w in widths.items():
        from ooxml import col_index
        sh.colw[col_index(cl)] = w

def q(n): return f"'{n}'"

# ============ names ============
SH_DASH="لوحة المعلومات"; SH_COA="دليل الحسابات"; SH_JRN="قيود اليومية"
SH_LDG="دفتر الأستاذ"; SH_TB="ميزان المراجعة"; SH_IS="قائمة الدخل"
SH_BS="قائمة المركز المالي"; SH_INV="الاستثمارات"; SH_PRF="توزيع الأرباح"
SH_RAT="تحليل النسب المالية"

dash=Sheet(SH_DASH); coa=Sheet(SH_COA); jrn=Sheet(SH_JRN); ldg=Sheet(SH_LDG)
tb=Sheet(SH_TB); is_=Sheet(SH_IS); bs=Sheet(SH_BS); inv=Sheet(SH_INV)
prf=Sheet(SH_PRF); rat=Sheet(SH_RAT)
for s in [dash,coa,jrn,ldg,tb,is_,bs,inv,prf,rat]:
    wb.add_sheet(s)

# ============ data ============
accounts = [
    ("1010","الصندوق","أصول","مدين"),
    ("1020","البنك","أصول","مدين"),
    ("1110","استثمار الذهب","أصول","مدين"),
    ("1120","استثمار الفضة","أصول","مدين"),
    ("1130","استثمار الأسهم","أصول","مدين"),
    ("1200","العملاء (مدينون)","أصول","مدين"),
    ("2010","الموردون (دائنون)","خصوم","دائن"),
    ("2020","مصروفات مستحقة","خصوم","دائن"),
    ("3010","رأس المال","حقوق ملكية","دائن"),
    ("3030","المسحوبات الشخصية","حقوق ملكية","مدين"),
    ("4010","المبيعات","إيرادات","دائن"),
    ("4020","عوائد وأرباح الاستثمار","إيرادات","دائن"),
    ("5010","المشتريات","مصروفات","مدين"),
    ("5020","تكلفة البضاعة المباعة","مصروفات","مدين"),
    ("5030","عمولات ورسوم","مصروفات","مدين"),
    ("5040","مصاريف أخرى","مصروفات","مدين"),
]
N=len(accounts); FIRST=4; LAST=FIRST+N-1
name_of={c:n for c,n,_,_ in accounts}

entries=[
    ("2026-01-05","J001","1020",500000,0,"إيداع رأس المال من المستثمر"),
    ("2026-01-05","J001","3010",0,500000,"إثبات رأس المال"),
    ("2026-01-10","J002","1110",150000,0,"شراء ذهب 500 جرام"),
    ("2026-01-10","J002","1020",0,150000,"سداد قيمة الذهب من البنك"),
    ("2026-01-12","J003","1120",40000,0,"شراء فضة 20 كجم"),
    ("2026-01-12","J003","1020",0,40000,"سداد قيمة الفضة من البنك"),
    ("2026-01-15","J004","1130",100000,0,"شراء محفظة أسهم"),
    ("2026-01-15","J004","1020",0,100000,"سداد قيمة الأسهم من البنك"),
    ("2026-01-20","J005","5030",1500,0,"عمولات ورسوم شراء"),
    ("2026-01-20","J005","1020",0,1500,"سداد العمولات"),
    ("2026-02-01","J006","1020",72000,0,"متحصلات بيع 200 جرام ذهب"),
    ("2026-02-01","J006","1110",0,60000,"إقفال تكلفة الذهب المباع"),
    ("2026-02-01","J006","4020",0,12000,"ربح بيع الذهب"),
    ("2026-02-10","J007","1020",3000,0,"توزيعات أرباح أسهم مستلمة"),
    ("2026-02-10","J007","4020",0,3000,"إثبات عوائد الأسهم"),
    ("2026-02-15","J008","5010",25000,0,"شراء بضاعة للمتاجرة"),
    ("2026-02-15","J008","1020",0,25000,"سداد قيمة المشتريات"),
    ("2026-02-20","J009","1020",34000,0,"متحصلات مبيعات"),
    ("2026-02-20","J009","4010",0,34000,"إثبات المبيعات"),
    ("2026-03-01","J010","3030",10000,0,"مسحوبات شخصية للمالك"),
    ("2026-03-01","J010","1020",0,10000,"سحب نقدي من البنك"),
    ("2026-03-05","J011","5040",2000,0,"مصاريف تشغيلية متنوعة"),
    ("2026-03-05","J011","1020",0,2000,"سداد المصاريف"),
    ("2026-03-10","J012","1120",15000,0,"شراء فضة إضافية بالأجل"),
    ("2026-03-10","J012","2010",0,15000,"استحقاق للمورد"),
    ("2026-03-15","J013","5040",1000,0,"مصاريف مستحقة غير مسددة"),
    ("2026-03-15","J013","2020",0,1000,"إثبات المصروف المستحق"),
]
# compute ledger
led={c:{"d":0.0,"c":0.0} for c,_,_,_ in accounts}
for _,_,code,d,c,_ in entries:
    led[code]["d"]+=d; led[code]["c"]+=c
for c in led: led[c]["net"]=led[c]["d"]-led[c]["c"]
def net(code): return led[code]["net"]
deb_sum=sum(e[3] for e in entries); cred_sum=sum(e[4] for e in entries)
assert abs(deb_sum-cred_sum)<1e-6, (deb_sum,cred_sum)

# =============== COA ===============
title(coa,"دليل الحسابات",4,sub="القائمة المرجعية لكل الحسابات — كل حساب له رقم يُستخدم في القيود")
header_row(coa,3,["رقم الحساب","اسم الحساب","التصنيف","طبيعة الرصيد"])
tfill={"أصول":LIGHT,"خصوم":ORANGE,"حقوق ملكية":GREENF,"إيرادات":BLUEHD,"مصروفات":ORANGE}
for i,(code,nm,typ,nat) in enumerate(accounts):
    r=FIRST+i
    cell(coa,f"A{r}",code,bold=True)
    cell(coa,f"B{r}",nm,align="right")
    cell(coa,f"C{r}",typ,fill=tfill[typ])
    cell(coa,f"D{r}",nat)
setcols(coa,{"A":12,"B":26,"C":16,"D":14})

# =============== JOURNAL ===============
JF=4; JL=63
title(jrn,"قيود اليومية",7,sub="أدخل: التاريخ + رقم الحساب + المبلغ في المدين أو الدائن. اسم الحساب يظهر تلقائياً. يجب تساوي المدين مع الدائن لكل قيد.")
header_row(jrn,3,["التاريخ","رقم القيد","رقم الحساب","اسم الحساب","مدين","دائن","البيان"])
for i in range(JF,JL+1):
    idx=i-JF
    nm_f=(f'IF(C{i}="","",IFERROR(INDEX({q(SH_COA)}!$B${FIRST}:$B${LAST},'
          f'MATCH(C{i},{q(SH_COA)}!$A${FIRST}:$A${LAST},0)),"رقم غير معرف"))')
    if idx<len(entries):
        d,jno,code,deb,cred,desc=entries[idx]
        cell(jrn,f"A{i}",d)
        cell(jrn,f"B{i}",jno)
        cell(jrn,f"C{i}",code,bold=True,color=BLUE)
        cell(jrn,f"D{i}",formula=nm_f,is_str=True,cached=name_of.get(code,""),align="right",color=GREEN)
        cell(jrn,f"E{i}",float(deb),fmt=CUR)
        cell(jrn,f"F{i}",float(cred),fmt=CUR)
        cell(jrn,f"G{i}",desc,align="right")
    else:
        cell(jrn,f"A{i}")
        cell(jrn,f"B{i}")
        cell(jrn,f"C{i}",color=BLUE)
        cell(jrn,f"D{i}",formula=nm_f,is_str=True,cached="",align="right",color=GREEN)
        cell(jrn,f"E{i}",fmt=CUR)
        cell(jrn,f"F{i}",fmt=CUR)
        cell(jrn,f"G{i}",align="right")
tr=JL+1
cell(jrn,f"D{tr}","الإجمالي",bold=True,fill=LIGHT,align="right")
cell(jrn,f"E{tr}",formula=f"SUM(E{JF}:E{JL})",cached=deb_sum,bold=True,fmt=CUR,fill=LIGHT)
cell(jrn,f"F{tr}",formula=f"SUM(F{JF}:F{JL})",cached=cred_sum,bold=True,fmt=CUR,fill=LIGHT)
cr=tr+1
cell(jrn,f"D{cr}","حالة التوازن",bold=True,fill=YELLOW,align="right")
jrn.merge(f"E{cr}:F{cr}")
cell(jrn,f"E{cr}",
     formula=f'IF(ROUND(E{tr}-F{tr},2)=0,"متوازن ✓ (المدين = الدائن)","خطأ: الفرق = "&TEXT(E{tr}-F{tr},"#,##0.00"))',
     is_str=True,cached="متوازن ✓ (المدين = الدائن)",bold=True,fill=YELLOW)
setcols(jrn,{"A":12,"B":10,"C":11,"D":24,"E":16,"F":16,"G":30})

# =============== LEDGER ===============
LF=4; LL=LF+N-1
title(ldg,"دفتر الأستاذ",7,sub="يُرحّل تلقائياً من قيود اليومية — يجمع حركة كل حساب (مدين/دائن) ويظهر رصيده")
header_row(ldg,3,["رقم الحساب","اسم الحساب","التصنيف","إجمالي المدين","إجمالي الدائن","الرصيد","طبيعة الرصيد"])
for i,(code,nm,typ,nat) in enumerate(accounts):
    r=LF+i
    cell(ldg,f"A{r}",formula=f"{q(SH_COA)}!A{FIRST+i}",is_str=True,cached=code,bold=True)
    cell(ldg,f"B{r}",formula=f"{q(SH_COA)}!B{FIRST+i}",is_str=True,cached=nm,align="right")
    cell(ldg,f"C{r}",formula=f"{q(SH_COA)}!C{FIRST+i}",is_str=True,cached=typ)
    cell(ldg,f"D{r}",formula=f'SUMIF({q(SH_JRN)}!$C${JF}:$C${JL},A{r},{q(SH_JRN)}!$E${JF}:$E${JL})',cached=led[code]["d"],fmt=CUR)
    cell(ldg,f"E{r}",formula=f'SUMIF({q(SH_JRN)}!$C${JF}:$C${JL},A{r},{q(SH_JRN)}!$F${JF}:$F${JL})',cached=led[code]["c"],fmt=CUR)
    cell(ldg,f"F{r}",formula=f"D{r}-E{r}",cached=led[code]["net"],bold=True,fmt=CUR)
    natv="مدين" if led[code]["net"]>0 else ("دائن" if led[code]["net"]<0 else "-")
    cell(ldg,f"G{r}",formula=f'IF(F{r}>0,"مدين",IF(F{r}<0,"دائن","-"))',is_str=True,cached=natv)
tr=LL+1
cell(ldg,f"C{tr}","الإجمالي",bold=True,fill=LIGHT,align="right")
cell(ldg,f"D{tr}",formula=f"SUM(D{LF}:D{LL})",cached=sum(led[c]['d'] for c in led),bold=True,fmt=CUR,fill=LIGHT)
cell(ldg,f"E{tr}",formula=f"SUM(E{LF}:E{LL})",cached=sum(led[c]['c'] for c in led),bold=True,fmt=CUR,fill=LIGHT)
cell(ldg,f"F{tr}",formula=f"SUM(F{LF}:F{LL})",cached=sum(led[c]['net'] for c in led),bold=True,fmt=CUR,fill=LIGHT)
setcols(ldg,{"A":12,"B":24,"C":14,"D":16,"E":16,"F":16,"G":13})

def netf(code):
    return (f'IFERROR(INDEX({q(SH_LDG)}!$F${LF}:$F${LL},'
            f'MATCH("{code}",{q(SH_LDG)}!$A${LF}:$A${LL},0)),0)')

# =============== TRIAL BALANCE ===============
TF=4; TL=TF+N-1
title(tb,"ميزان المراجعة",4,sub="يُرحّل تلقائياً من دفتر الأستاذ — يجب تساوي مجموع المدين مع مجموع الدائن")
header_row(tb,3,["رقم الحساب","اسم الحساب","رصيد مدين","رصيد دائن"])
tdeb=tcred=0.0
for i,(code,nm,typ,nat) in enumerate(accounts):
    r=TF+i; lr=LF+i
    n=led[code]["net"]; dv=n if n>0 else 0.0; cv=-n if n<0 else 0.0
    tdeb+=dv; tcred+=cv
    cell(tb,f"A{r}",formula=f"{q(SH_LDG)}!A{lr}",is_str=True,cached=code,bold=True)
    cell(tb,f"B{r}",formula=f"{q(SH_LDG)}!B{lr}",is_str=True,cached=nm,align="right")
    cell(tb,f"C{r}",formula=f"IF({q(SH_LDG)}!F{lr}>0,{q(SH_LDG)}!F{lr},0)",cached=dv,fmt=CUR)
    cell(tb,f"D{r}",formula=f"IF({q(SH_LDG)}!F{lr}<0,-{q(SH_LDG)}!F{lr},0)",cached=cv,fmt=CUR)
tr=TL+1
cell(tb,f"B{tr}","الإجمالي",bold=True,fill=LIGHT,align="right")
cell(tb,f"C{tr}",formula=f"SUM(C{TF}:C{TL})",cached=tdeb,bold=True,fmt=CUR,fill=LIGHT)
cell(tb,f"D{tr}",formula=f"SUM(D{TF}:D{TL})",cached=tcred,bold=True,fmt=CUR,fill=LIGHT)
cr=tr+1
cell(tb,f"B{cr}","حالة التوازن",bold=True,fill=YELLOW,align="right")
tb.merge(f"C{cr}:D{cr}")
cell(tb,f"C{cr}",formula=f'IF(ROUND(C{tr}-D{tr},2)=0,"متوازن ✓","غير متوازن ✗ الفرق="&TEXT(C{tr}-D{tr},"#,##0"))',
     is_str=True,cached="متوازن ✓",bold=True,fill=YELLOW)
setcols(tb,{"A":12,"B":24,"C":18,"D":18})

# =============== INCOME STATEMENT ===============
rev_sales=-net('4010'); rev_ret=-net('4020'); total_rev=rev_sales+rev_ret
e_pur=net('5010'); e_cogs=net('5020'); e_com=net('5030'); e_oth=net('5040')
total_exp=e_pur+e_cogs+e_com+e_oth
net_profit=total_rev-total_exp
title(is_,"قائمة الدخل",3,sub="تُحسب تلقائياً — الإيرادات ناقص المصروفات = صافي الربح")
cell(is_,"A3","الإيرادات",bold=True,color=WHITE,fill=HEADER,align="right"); cell(is_,"B3","",fill=HEADER)
cell(is_,"A4","المبيعات",align="right"); cell(is_,"B4",formula=f"-({netf('4010')})",cached=rev_sales,fmt=CUR)
cell(is_,"A5","عوائد وأرباح الاستثمار",align="right"); cell(is_,"B5",formula=f"-({netf('4020')})",cached=rev_ret,fmt=CUR)
cell(is_,"A6","إجمالي الإيرادات",bold=True,fill=GREENF,align="right")
cell(is_,"B6",formula="B4+B5",cached=total_rev,bold=True,fmt=CUR,fill=GREENF); IS_REV=6
cell(is_,"A8","المصروفات",bold=True,color=WHITE,fill=HEADER,align="right"); cell(is_,"B8","",fill=HEADER)
cell(is_,"A9","المشتريات",align="right"); cell(is_,"B9",formula=netf('5010'),cached=e_pur,fmt=CUR)
cell(is_,"A10","تكلفة البضاعة المباعة",align="right"); cell(is_,"B10",formula=netf('5020'),cached=e_cogs,fmt=CUR)
cell(is_,"A11","عمولات ورسوم",align="right"); cell(is_,"B11",formula=netf('5030'),cached=e_com,fmt=CUR)
cell(is_,"A12","مصاريف أخرى",align="right"); cell(is_,"B12",formula=netf('5040'),cached=e_oth,fmt=CUR)
cell(is_,"A13","إجمالي المصروفات",bold=True,fill=ORANGE,align="right")
cell(is_,"B13",formula="SUM(B9:B12)",cached=total_exp,bold=True,fmt=CUR,fill=ORANGE); IS_EXP=13
cell(is_,"A15","صافي الربح (الخسارة)",bold=True,size=13,color=WHITE,fill=NAVY,align="right")
cell(is_,"B15",formula=f"B{IS_REV}-B{IS_EXP}",cached=net_profit,bold=True,size=13,color=WHITE,fmt=CUR,fill=NAVY); IS_NET=15
setcols(is_,{"A":28,"B":20})

# =============== BALANCE SHEET ===============
a_cash=net('1010'); a_bank=net('1020'); a_gold=net('1110'); a_silver=net('1120')
a_stock=net('1130'); a_clients=net('1200')
total_assets=a_cash+a_bank+a_gold+a_silver+a_stock+a_clients
l_sup=-net('2010'); l_acc=-net('2020'); total_liab=l_sup+l_acc
cap=-net('3010'); draw=-net('3030'); total_eq=cap+draw+net_profit
title(bs,"قائمة المركز المالي (الميزانية)",3,sub="تُحسب تلقائياً — إجمالي الأصول = الخصوم + حقوق الملكية")
cell(bs,"A3","الأصول",bold=True,color=WHITE,fill=HEADER,align="right"); cell(bs,"B3","",fill=HEADER)
rowsA=[("الصندوق","1010",a_cash),("البنك","1020",a_bank),("استثمار الذهب","1110",a_gold),
       ("استثمار الفضة","1120",a_silver),("استثمار الأسهم","1130",a_stock),("العملاء (مدينون)","1200",a_clients)]
for i,(nm,cd,val) in enumerate(rowsA):
    r=4+i; cell(bs,f"A{r}",nm,align="right"); cell(bs,f"B{r}",formula=netf(cd),cached=val,fmt=CUR)
cell(bs,"A10","إجمالي الأصول",bold=True,fill=GREENF,align="right")
cell(bs,"B10",formula="SUM(B4:B9)",cached=total_assets,bold=True,fmt=CUR,fill=GREENF); BS_ASSETS=10
cell(bs,"A12","الخصوم",bold=True,color=WHITE,fill=HEADER,align="right"); cell(bs,"B12","",fill=HEADER)
cell(bs,"A13","الموردون (دائنون)",align="right"); cell(bs,"B13",formula=f"-({netf('2010')})",cached=l_sup,fmt=CUR)
cell(bs,"A14","مصروفات مستحقة",align="right"); cell(bs,"B14",formula=f"-({netf('2020')})",cached=l_acc,fmt=CUR)
cell(bs,"A15","إجمالي الخصوم",bold=True,fill=ORANGE,align="right")
cell(bs,"B15",formula="B13+B14",cached=total_liab,bold=True,fmt=CUR,fill=ORANGE); BS_LIAB=15
cell(bs,"A17","حقوق الملكية",bold=True,color=WHITE,fill=HEADER,align="right"); cell(bs,"B17","",fill=HEADER)
cell(bs,"A18","رأس المال",align="right"); cell(bs,"B18",formula=f"-({netf('3010')})",cached=cap,fmt=CUR); BS_CAP=18
cell(bs,"A19","يُطرح: المسحوبات الشخصية",align="right"); cell(bs,"B19",formula=f"-({netf('3030')})",cached=draw,fmt=CUR)
cell(bs,"A20","صافي ربح الفترة",align="right"); cell(bs,"B20",formula=f"{q(SH_IS)}!B{IS_NET}",cached=net_profit,fmt=CUR,color=GREEN)
cell(bs,"A21","إجمالي حقوق الملكية",bold=True,fill=GREENF,align="right")
cell(bs,"B21",formula="B18+B19+B20",cached=total_eq,bold=True,fmt=CUR,fill=GREENF); BS_EQ=21
cell(bs,"A23","إجمالي الخصوم وحقوق الملكية",bold=True,size=12,color=WHITE,fill=NAVY,align="right")
cell(bs,"B23",formula=f"B{BS_LIAB}+B{BS_EQ}",cached=total_liab+total_eq,bold=True,size=12,color=WHITE,fmt=CUR,fill=NAVY)
cell(bs,"A24","حالة التوازن",bold=True,fill=YELLOW,align="right")
cell(bs,"B24",formula=f'IF(ROUND(B{BS_ASSETS}-B23,2)=0,"متوازن ✓","فرق="&TEXT(B{BS_ASSETS}-B23,"#,##0"))',
     is_str=True,cached="متوازن ✓",bold=True,fill=YELLOW)
setcols(bs,{"A":30,"B":20})

# =============== INVESTMENTS ===============
title(inv,"متابعة الاستثمارات (ذهب / فضة / أسهم)",9,sub="الخلايا الصفراء للإدخال: الكمية وسعر الشراء وسعر السوق الحالي. الباقي يُحسب تلقائياً.")
header_row(inv,3,["النوع","الوحدة","الكمية / الوزن","متوسط سعر الشراء","إجمالي التكلفة","سعر السوق الحالي","القيمة السوقية","ربح/خسارة غير محققة","نسبة العائد %"])
invrows=[("الذهب","جرام",300,300,340),("الفضة","كيلو",27.5,2000,2150),("الأسهم","سهم",1000,100,112)]
IF_=4
cost_t=mv_t=unr_t=0.0
invmv=[]
for i,(nm,unit,qty,buy,mkt) in enumerate(invrows):
    r=IF_+i
    cost=qty*buy; mv=qty*mkt; unr=mv-cost; ret=unr/cost if cost else 0
    cost_t+=cost; mv_t+=mv; unr_t+=unr; invmv.append(mv)
    cell(inv,f"A{r}",nm,bold=True,align="right",fill=LIGHT)
    cell(inv,f"B{r}",unit)
    cell(inv,f"C{r}",float(qty),fmt=NUM,color=BLUE,fill=YELLOW)
    cell(inv,f"D{r}",float(buy),fmt=CUR,color=BLUE,fill=YELLOW)
    cell(inv,f"E{r}",formula=f"C{r}*D{r}",cached=cost,fmt=CUR)
    cell(inv,f"F{r}",float(mkt),fmt=CUR,color=BLUE,fill=YELLOW)
    cell(inv,f"G{r}",formula=f"C{r}*F{r}",cached=mv,fmt=CUR)
    cell(inv,f"H{r}",formula=f"G{r}-E{r}",cached=unr,bold=True,fmt=CUR)
    cell(inv,f"I{r}",formula=f"IFERROR(H{r}/E{r},0)",cached=ret,fmt=PCT)
IL=IF_+len(invrows)-1; tr=IL+1
cell(inv,f"A{tr}","الإجمالي",bold=True,fill=NAVY,color=WHITE,align="right")
for cl in ["B","C","D","F"]: cell(inv,f"{cl}{tr}","",fill=NAVY)
cell(inv,f"E{tr}",formula=f"SUM(E{IF_}:E{IL})",cached=cost_t,bold=True,fmt=CUR,fill=NAVY,color=WHITE)
cell(inv,f"G{tr}",formula=f"SUM(G{IF_}:G{IL})",cached=mv_t,bold=True,fmt=CUR,fill=NAVY,color=WHITE)
cell(inv,f"H{tr}",formula=f"SUM(H{IF_}:H{IL})",cached=unr_t,bold=True,fmt=CUR,fill=NAVY,color=WHITE)
cell(inv,f"I{tr}",formula=f"IFERROR(H{tr}/E{tr},0)",cached=(unr_t/cost_t if cost_t else 0),bold=True,fmt=PCT,fill=NAVY,color=WHITE)
INV_TOT=tr
inv.merge(f"A{tr+2}:I{tr+2}")
cell(inv,f"A{tr+2}","ملاحظة: يُفضّل أن يطابق إجمالي التكلفة أرصدة حسابات الاستثمار في دفتر الأستاذ. حدّث سعر السوق الحالي دورياً لمعرفة الربح/الخسارة غير المحققة = القيمة السوقية − التكلفة.",align="right",wrap=True,bd=False,size=9,color=GREY)
inv.rowh[tr+2]=34
setcols(inv,{"A":12,"B":10,"C":14,"D":16,"E":16,"F":16,"G":16,"H":18,"I":13})

# =============== PROFIT DISTRIBUTION ===============
inv_share=net_profit*0.5; op_share=net_profit*0.5
title(prf,"توزيع الأرباح بين المستثمر والعامل",4,sub="عدّل نسبة المستثمر في الخلية الصفراء — الحصص تُحسب تلقائياً من صافي الربح")
cell(prf,"A3","البند",bold=True,color=WHITE,fill=HEADER,align="right")
cell(prf,"B3","القيمة",bold=True,color=WHITE,fill=HEADER)
cell(prf,"A4","صافي ربح الفترة",bold=True,align="right",fill=LIGHT)
cell(prf,"B4",formula=f"{q(SH_IS)}!B{IS_NET}",cached=net_profit,bold=True,fmt=CUR,fill=LIGHT,color=GREEN)
cell(prf,"A5","نسبة المستثمر (صاحب رأس المال)",align="right")
cell(prf,"B5",0.5,fmt=PCT,color=BLUE,fill=YELLOW); PRF_RATE=5
cell(prf,"A6","نسبة العامل (المشغّل)",align="right")
cell(prf,"B6",formula=f"1-B{PRF_RATE}",cached=0.5,fmt=PCT)
cell(prf,"A8","حصة المستثمر من الربح",bold=True,align="right",fill=GREENF)
cell(prf,"B8",formula="B4*B5",cached=inv_share,bold=True,fmt=CUR,fill=GREENF); PRF_INV=8
cell(prf,"A9","حصة العامل من الربح",bold=True,align="right",fill=GREENF)
cell(prf,"B9",formula="B4*B6",cached=op_share,bold=True,fmt=CUR,fill=GREENF); PRF_OP=9
cell(prf,"A11","ملخص حق المستثمر",bold=True,color=WHITE,fill=HEADER,align="right"); cell(prf,"B11","",fill=HEADER)
cell(prf,"A12","رأس المال المستثمر",align="right"); cell(prf,"B12",formula=f"{q(SH_BS)}!B{BS_CAP}",cached=cap,fmt=CUR)
cell(prf,"A13","+ حصته من أرباح الفترة",align="right"); cell(prf,"B13",formula=f"B{PRF_INV}",cached=inv_share,fmt=CUR)
cell(prf,"A14","= إجمالي حق المستثمر",bold=True,size=12,color=WHITE,fill=NAVY,align="right")
cell(prf,"B14",formula="B12+B13",cached=cap+inv_share,bold=True,size=12,color=WHITE,fmt=CUR,fill=NAVY)
setcols(prf,{"A":32,"B":20})

# =============== RATIOS ===============
title(rat,"تحليل النسب المالية",4,sub="مؤشرات تُحسب تلقائياً من القوائم لقياس السيولة والربحية والعائد")
header_row(rat,3,["النسبة","القيمة","المعادلة","الدلالة"])
BSA=f"{q(SH_BS)}!B{BS_ASSETS}"; BSL=f"{q(SH_BS)}!B{BS_LIAB}"; BSC=f"{q(SH_BS)}!B{BS_CAP}"
ISN=f"{q(SH_IS)}!B{IS_NET}"; ISR=f"{q(SH_IS)}!B{IS_REV}"; ISE=f"{q(SH_IS)}!B{IS_EXP}"
INVCOST=f"{q(SH_INV)}!E{INV_TOT}"; INVUNR=f"{q(SH_INV)}!H{INV_TOT}"
inva=f"({q(SH_BS)}!B6+{q(SH_BS)}!B7+{q(SH_BS)}!B8)"
invassets=a_gold+a_silver+a_stock
def dz(a,b): return a/b if b else 0
ratios=[
    ("نسبة التداول (السيولة)",f"IFERROR({BSA}/{BSL},0)",dz(total_assets,total_liab),MULT,"الأصول المتداولة ÷ الخصوم المتداولة","قدرة المشروع على سداد التزاماته قصيرة الأجل"),
    ("هامش صافي الربح",f"IFERROR({ISN}/{ISR},0)",dz(net_profit,total_rev),PCT,"صافي الربح ÷ إجمالي الإيرادات","كم يتبقى ربحاً من كل ريال إيراد"),
    ("العائد على رأس المال (ROI)",f"IFERROR({ISN}/{BSC},0)",dz(net_profit,cap),PCT,"صافي الربح ÷ رأس المال","نسبة العائد على أموال المستثمر — الأهم للمستثمر"),
    ("العائد على الأصول (ROA)",f"IFERROR({ISN}/{BSA},0)",dz(net_profit,total_assets),PCT,"صافي الربح ÷ إجمالي الأصول","كفاءة استخدام الأصول في توليد الأرباح"),
    ("نسبة الاستثمارات إلى الأصول",f"IFERROR({inva}/{BSA},0)",dz(invassets,total_assets),PCT,"(ذهب+فضة+أسهم) ÷ إجمالي الأصول","حجم الأموال الموظّفة في الاستثمار"),
    ("نسبة الربح غير المحقق",f"IFERROR({INVUNR}/{INVCOST},0)",dz(unr_t,cost_t),PCT,"الربح غير المحقق ÷ تكلفة الاستثمارات","الأرباح الدفترية الكامنة في المحفظة حالياً"),
    ("نسبة المصروفات إلى الإيرادات",f"IFERROR({ISE}/{ISR},0)",dz(total_exp,total_rev),PCT,"إجمالي المصروفات ÷ إجمالي الإيرادات","كلما قلّت كان المشروع أكفأ"),
]
RF=4
for i,(nm,fo,cv,fm,eq,mean) in enumerate(ratios):
    r=RF+i
    cell(rat,f"A{r}",nm,bold=True,align="right",fill=LIGHT)
    cell(rat,f"B{r}",formula=fo,cached=cv,bold=True,fmt=fm)
    cell(rat,f"C{r}",eq,align="right",size=10)
    cell(rat,f"D{r}",mean,align="right",size=10,wrap=True)
    rat.rowh[r]=30
setcols(rat,{"A":28,"B":14,"C":30,"D":34})

# =============== DASHBOARD ===============
setcols(dash,{c:17 for c in ["A","B","C","D","E","F","G","H"]})
title(dash,"لوحة المعلومات — نظام محاسبي متكامل للاستثمار",8,sub="ملخص تنفيذي: رأس المال والأرباح وتوزيع الاستثمارات — للعرض على المستثمر")
kpis=[
    ("رأس المال",f"{q(SH_BS)}!B{BS_CAP}",cap,NAVY),
    ("إجمالي الأصول",f"{q(SH_BS)}!B{BS_ASSETS}",total_assets,HEADER),
    ("إجمالي الإيرادات",f"{q(SH_IS)}!B{IS_REV}",total_rev,G1),
    ("صافي الربح",f"{q(SH_IS)}!B{IS_NET}",net_profit,G1),
    ("القيمة السوقية للاستثمارات",f"{q(SH_INV)}!G{INV_TOT}",mv_t,G2),
    ("الربح غير المحقق",f"{q(SH_INV)}!H{INV_TOT}",unr_t,G2),
    ("حصة المستثمر من الربح",f"{q(SH_PRF)}!B{PRF_INV}",inv_share,G3),
    ("حصة العامل من الربح",f"{q(SH_PRF)}!B{PRF_OP}",op_share,G3),
]
start=4
for i,(lab,fo,cv,color) in enumerate(kpis):
    block=i//4; ci=i%4
    c1=col_letter(1+ci*2); c2=col_letter(2+ci*2)
    lr=start+block*3; vr=lr+1
    dash.merge(f"{c1}{lr}:{c2}{lr}")
    cell(dash,f"{c1}{lr}",lab,bold=True,color=WHITE,fill=color,wrap=True)
    dash.merge(f"{c1}{vr}:{c2}{vr}")
    cell(dash,f"{c1}{vr}",formula=fo,cached=cv,bold=True,size=14,fmt=CUR0,fill=LIGHT)
    dash.rowh[lr]=20; dash.rowh[vr]=26

d0=12
cell(dash,f"A{d0}","توزيع الاستثمارات",bold=True,color=WHITE,fill=NAVY,align="right")
cell(dash,f"B{d0}","القيمة السوقية",bold=True,color=WHITE,fill=NAVY)
inv_names=["الذهب","الفضة","الأسهم"]
for i,nm in enumerate(inv_names):
    r=d0+1+i; cell(dash,f"A{r}",nm,align="right"); cell(dash,f"B{r}",formula=f"{q(SH_INV)}!G{IF_+i}",cached=invmv[i],fmt=CUR0)
inv_first=d0+1; inv_last=d0+3

d1=d0+5
cell(dash,f"A{d1}","الأداء المالي",bold=True,color=WHITE,fill=NAVY,align="right")
cell(dash,f"B{d1}","المبلغ",bold=True,color=WHITE,fill=NAVY)
perf=[("الإيرادات",f"{q(SH_IS)}!B{IS_REV}",total_rev),("المصروفات",f"{q(SH_IS)}!B{IS_EXP}",total_exp),("صافي الربح",f"{q(SH_IS)}!B{IS_NET}",net_profit)]
for i,(nm,fo,cv) in enumerate(perf):
    r=d1+1+i; cell(dash,f"A{r}",nm,align="right"); cell(dash,f"B{r}",formula=fo,cached=cv,fmt=CUR0)
perf_first=d1+1; perf_last=d1+3

d2=d1+5
cell(dash,f"A{d2}","توزيع الأرباح",bold=True,color=WHITE,fill=NAVY,align="right")
cell(dash,f"B{d2}","المبلغ",bold=True,color=WHITE,fill=NAVY)
split=[("حصة المستثمر",f"{q(SH_PRF)}!B{PRF_INV}",inv_share),("حصة العامل",f"{q(SH_PRF)}!B{PRF_OP}",op_share)]
for i,(nm,fo,cv) in enumerate(split):
    r=d2+1+i; cell(dash,f"A{r}",nm,align="right"); cell(dash,f"B{r}",formula=fo,cached=cv,fmt=CUR0)
split_first=d2+1; split_last=d2+2

# ---- charts ----
DN=q(SH_DASH)
wb.charts.append(pie_chart("توزيع الاستثمارات حسب القيمة السوقية",
    f"{DN}!$A${inv_first}:$A${inv_last}", inv_names,
    f"{DN}!$B${inv_first}:$B${inv_last}", invmv))
wb.charts.append(bar_chart("الإيرادات مقابل المصروفات وصافي الربح",
    f"{DN}!$A${perf_first}:$A${perf_last}", [p[0] for p in perf],
    f"{DN}!$B${perf_first}:$B${perf_last}", [p[2] for p in perf]))
wb.charts.append(pie_chart("توزيع الأرباح (مستثمر / عامل)",
    f"{DN}!$A${split_first}:$A${split_last}", [s[0] for s in split],
    f"{DN}!$B${split_first}:$B${split_last}", [s[2] for s in split]))
# anchors (0-based col/row); place to the right of data columns A/B
anchors=[
    (3, 11, 10, 27, "rId1", 2, "Chart 1"),
    (3, 28, 10, 44, "rId2", 3, "Chart 2"),
    (3, 45, 10, 61, "rId3", 4, "Chart 3"),
]
wb.drawing_xml=drawing_xml(anchors)
dash.drawing_rid="rId1"

out = sys.argv[1] if len(sys.argv)>1 else "accounting.xlsx"
wb.save(out)
print("SAVED", out)
print("checks: journal balanced =", abs(deb_sum-cred_sum)<1e-6,
      "| TB dr==cr =", abs(tdeb-tcred)<1e-6,
      "| BS assets==L+E =", abs(total_assets-(total_liab+total_eq))<1e-6)
print("net_profit =", net_profit, "| total_assets =", total_assets,
      "| cap =", cap, "| inv_share =", inv_share)
