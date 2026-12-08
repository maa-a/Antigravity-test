import json, csv, openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.workbook.properties import CalcProperties
from openpyxl.formatting.rule import CellIsRule
U='/root/.claude/uploads/7de773b2-4cca-50f1-960e-e8b509417579/'
s=json.load(open('/tmp/claude-0/s/112996373077/scratchpad/seisan_rows.json'))
rows=list(csv.reader(open(U+'f4bfe9a2-12.8_______.csv',encoding='cp932')))
logi={r[3]:int(r[7]) for r in rows[1:] if len(r)>7}
sap={};name={}
for r in openpyxl.load_workbook(U+'88834c5d-12.8SAP___.xlsx',read_only=True,data_only=True)['XTab DS_1'].iter_rows(min_row=2,values_only=True):
    if r[1]: sap[r[1]]=sap.get(r[1],0)+(r[5] or 0); name[r[1]]=r[2]
d=openpyxl.load_workbook(U+'130c8dc6-____________2____________.xlsx',data_only=True).worksheets[0]
diffI={str(r[0]):(r[8] or 0) for r in d.iter_rows(min_row=6,values_only=True) if r[0]}
pack={'CX2509JKSPOSC-KG5':5,'CX2509JKSPOSC-SJ9':9,'CX2509JKSSKFINGER':10}
more={'CX2509JKSSKFINGER':3600,'CX2509JKSPOSC-KG5':4528,'CX2509JKSPOSC-SJ9':10480}
n=lambda x: round(float(x)) if x not in (None,'') else 0
items=[]
for jan,v in s.items():
    c=v['A']; p=pack.get(c,1)
    items.append(dict(jan=jan,code=c,name=v['C'],U=n(v.get('U')),AB=n(v.get('AB')),AC=n(v.get('AC')),CH=n(v.get('CH')),CE=n(v.get('CE')),
        sap=sap.get(c,0),more=more.get(c,0),dec=max(diffI.get(jan,0),0)*p,logi=None if logi.get(c) is None else logi[c]*p,p=p))
confirmed={'CX2509JKSMPOSCKV','CX2509JKSBBDG-KG5','CX2509JKSBBDG-SJ9','CX2509JKSBSTK-KG5','CX2509JKSBSTK-SJ9','CX2509JKSCF-SJMH',
 'CX2509JKSBMCPA-KG5','CX2509JKSBMCPA-SJ5','CX2509JKSGEHAIRBD','CX2509JKSBANDAGE','CX2509JKSDTPCHCLP','CX2509JKSNBECOBAG','CX2509JKSPLANNER'}

F='Calibri'; th=Side(style='thin',color='BFBFBF'); BD=Border(left=th,right=th,top=th,bottom=th)
HF=PatternFill('solid',fgColor='305496'); IN=PatternFill('solid',fgColor='FFF2CC'); TF=PatternFill('solid',fgColor='D9E1F2')
NUM='#,##0;[Red]-#,##0'
wb=openpyxl.Workbook()
def head(ws,row,hdrs,widths):
    for i,(h,w) in enumerate(zip(hdrs,widths),1):
        c=ws.cell(row,i,h); c.font=Font(name=F,bold=True,color='FFFFFF'); c.fill=HF; c.border=BD
        c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        ws.column_dimensions[c.column_letter].width=w
    ws.row_dimensions[row].height=45
def note(ws,r,t,size=None,bold=False,color='595959'):
    ws.cell(r,1,t).font=Font(name=F,size=size or 10,bold=bold,color=color)

# ---- Sheet1 戻し数量
ws=wb.active; ws.title='①東京・名古屋 二重払出の戻し'
note(ws,1,'東京（池袋）検品差異の二重払出 ― SAPに戻す数量',14,True,'000000')
note(ws,2,'出典：清算データ「【清算(卸値67％)】_検品差異」U列（東京検品差異・AD列「誤り入力」）／AB列「名古屋 販売数(東京差異入ってる)」／AC列「名古屋 販売数」')
note(ws,3,'判定：SAP(12/8) ＝ 清算の理論在庫(CH) ＋ 3会場差異(CE・SAP未処理) − U列 が成り立つ品目＝東京差異をSAPで二重に減らしている品目。黄色セルに対応を記入してください。')
H=5
hd=['No.','JAN','品目コード','品目名','東京検品差異\n（清算U列）','名古屋販売数\n東京差異入り(AB)\n※お菓子はセット数','名古屋販売数\n(AC)','AB−AC','SAPに戻す数量\n（SAP単位）',
    'SAP 12/8\n(全倉庫合算)','12月の払出予定\n(払出漏れ＋差異)','戻し・払出後の\nSAP見込み','ロジ 12/8\n(SAP単位)','ロジ−SAP見込み','備考','対応方針（記入）','処理日・担当（記入）']
head(ws,H,hd,[5,15,20,40,11,13,11,8,12,12,13,13,12,11,38,28,16])
r=H+1; k=1
for it in items:
    if it['code'] not in confirmed and it['code']!='CX2509JKSSKFINGER': continue
    snack=it['code']=='CX2509JKSSKFINGER'
    vals=[k,it['jan'],it['code'],it['name'],it['U'],it['AB'],it['AC']]
    for i,x in enumerate(vals,1): ws.cell(r,i,x)
    ws.cell(r,8,f'=F{r}*{it["p"]}-G{r}' if it['p']>1 else f'=F{r}-G{r}')
    ws.cell(r,9,0 if snack else f'=E{r}*{it["p"]}')
    ws.cell(r,10,it['sap']); ws.cell(r,11,it['more']+it['dec'])
    ws.cell(r,12,f'=J{r}-K{r}+I{r}')
    if it['logi'] is None: ws.cell(r,13,'（ロジ対象外）'); ws.cell(r,14,'')
    else: ws.cell(r,13,it['logi']); ws.cell(r,14,f'=M{r}-L{r}')
    rem={'CX2509JKSBBDG-KG5':'戻した後も+138残る（3会場の検品で実物+151＝マイナス差異。②シート参照）',
         'CX2509JKSBMCPA-SJ5':'戻した後もロジが109少ない（11/17海外出荷数の件。②シート参照）',
         'CX2509JKSSKFINGER':'東京差異3セット（30個）。12月の差異払出は差異ファイルの3セット（30個）で行う（清算の3会場差異6セット＝60個は東京差異を含む数）。ロジ対象外のため③シートで基準を置き換えて処理数を出している',
         'CX2509JKSMPOSCKV':'戻した後もロジが3少ない（②シート参照）'}.get(it['code'],'')
    ws.cell(r,15,rem)
    for c in range(1,18):
        cell=ws.cell(r,c); cell.border=BD; cell.font=Font(name=F)
        if c in (5,6,7,8,9,10,11,12,13,14): cell.number_format=NUM
        if c in (15,): cell.alignment=Alignment(wrap_text=True,vertical='top')
    for c in (16,17): ws.cell(r,c).fill=IN
    ws.cell(r,9).font=Font(name=F,bold=True)
    r+=1; k+=1
end=r-1
ws.cell(r,4,'合計').font=Font(name=F,bold=True)
for c in (5,9):
    L=ws.cell(H,c).column_letter; ws.cell(r,c,f'=SUM({L}{H+1}:{L}{end})').number_format=NUM
for c in range(1,18): ws.cell(r,c).fill=TF; ws.cell(r,c).border=BD; ws.cell(r,c).font=Font(name=F,bold=True)
note(ws,r+2,'※確認方法：SAPの名古屋会場の払出伝票の数量が「AB列（東京差異入り）」なら二重払出で確定。「AC列」なら別の原因。')
note(ws,r+3,'※ポストカードセット（東京差異 各4セット）は単位の問題（指摘済み）と重なるため、②シートで扱う。')
ws.freeze_panes=f'E{H+1}'

# ---- Sheet2 残る差異
ws2=wb.create_sheet('②残る差異')
note(ws2,1,'①の戻し・12月の払出をした後も残る差異（ロジ12/8 と SAP見込みの比較）',14,True,'000000')
note(ws2,2,'SAP見込み＝SAP(12/8 全倉庫合算) − 払出漏れ（梅田）− 12月の検品差異払出（差異ファイルI列のプラス）＋ ①の戻し。ロジはSAP単位（ポストカードは×5・×9）。')
note(ws2,3,'黄色セルに対応方針を記入してください。')
hd2=['No.','区分','JAN','品目コード','品目名','清算 理論在庫\n(CH)','SAP 12/8\n(合算)','12月の払出予定','①の戻し','SAP見込み','ロジ 12/8\n(SAP単位)','差\n(ロジ−SAP見込み)','推定原因','確認したいこと','対応方針（記入）','処理日・担当（記入）']
head(ws2,H,hd2,[5,12,15,20,38,11,11,11,9,11,11,11,42,36,28,16])
cause={
 'CX2509JKSBBDG-KG5':('マイナス差異','3会場の検品で実物が151多かった（差異 −151）。マイナス差異は無視のルールのためSAPに入らない。残り−13はロジ側の小さな差。','実物が多い分（+151）をSAPに入庫として戻すか、このままにするか'),
 'CX2509JKSBSTK-SJ9':('マイナス差異','3会場の検品で実物が1多かった（差異 −1）。','同上'),
 'CX2509JKSCF-KGGO':('マイナス差異','3会場の検品で実物が1多かった（差異 −1）。東京差異1は二重払出の形に合わない。','同上'),
 'CX2509JKSBMCPA-SJ5':('出荷数','11/17海外出荷：SAP払出400。ロジは清算の理論在庫より509減っており、懐玉玉折（500出荷）と同じく約500出たように見える。','ロジの11/17出荷実績が400か500か'),
 'CX2509JKSIRG-GO15':('検品結果','3会場の検品で0（差異1）だが、ロジに1個ある。','12月の差異払出から外すか'),
 'CX2509JKSIRG-GO17':('検品結果','3会場の検品で0（差異1）だが、ロジに1個あり神戸に引当済み。','12月の差異払出から外すか'),
 'CX2509JKSIRG-GE17':('検品結果','3会場の検品で0（差異2）だが、ロジに1個あり神戸に引当済み（阿部さん用リストは「遠藤さん持ち込み」）。','差異払出を1にするか、持ち込み分との関係'),
 'CX2509JKSIRG-GE11':('不明','清算28／SAP22／ロジ19で3つとも違う。福岡で実物+7（差異 −7）。11/6まではSAPの「その他(ZZ01)」に9個あった。','ZZ01の9個の行き先、福岡の+7の扱い'),
 'CX2509JKSPOSC-KG5':('単位（指摘済み）','SAPの枚数とロジのセット数の混在。東京差異4セット（20枚）も二重払出の可能性。','単位の整理と合わせて確認'),
 'CX2509JKSPOSC-SJ9':('単位（指摘済み）','同上。東京差異4セット（36枚）。','単位の整理と合わせて確認'),
 'CX2509JKSMUSICBOX':('小さな差','清算13／SAP12／ロジ10。','破損・サンプル等の記録漏れか'),
}
r=H+1; k=1
for it in items:
    if it['logi'] is None: continue
    back=(it['U']*it['p']) if it['code'] in confirmed else 0
    exp=it['sap']-it['more']-it['dec']+back
    dif=it['logi']-exp
    if dif==0 and it['code'] not in cause: continue
    cat,cs,q=cause.get(it['code'],('小さな差','ロジがSAP・清算より少し少ない／多い。','破損・サンプル・不良の記録漏れか'))
    vals=[k,cat,it['jan'],it['code'],it['name'],it['CH'],it['sap'],it['more']+it['dec'],back]
    for i,x in enumerate(vals,1): ws2.cell(r,i,x)
    ws2.cell(r,10,f'=G{r}-H{r}+I{r}'); ws2.cell(r,11,it['logi']); ws2.cell(r,12,f'=K{r}-J{r}')
    ws2.cell(r,13,cs); ws2.cell(r,14,q)
    for c in range(1,17):
        cell=ws2.cell(r,c); cell.border=BD; cell.font=Font(name=F)
        if 6<=c<=12: cell.number_format=NUM
        if c in (13,14): cell.alignment=Alignment(wrap_text=True,vertical='top')
    for c in (15,16): ws2.cell(r,c).fill=IN
    ws2.cell(r,12).font=Font(name=F,bold=True)
    r+=1; k+=1
end2=r-1
ws2.conditional_formatting.add(f'L{H+1}:L{end2}',CellIsRule(operator='notEqual',formula=['0'],fill=PatternFill('solid',fgColor='FCE4D6')))
ws2.freeze_panes=f'F{H+1}'; ws2.auto_filter.ref=f'A{H}:P{end2}'
note(ws2,r+1,'※宿儺の指風お菓子・脱兎クリップのみ（JANなし）はロジに無いため、③シートで基準を置き換えて差異の処理数を出している。')
# ---- Sheet3 調整方法（SAPは戻せない → 今後の払出を減らさないことで合わせる）
ws3=wb.create_sheet('③調整方法（減らさない数量）')
note(ws3,1,'SAPは数量を戻せないため、今後の払出で「減らさない」ことで ロジ に合わせる',14,True,'000000')
note(ws3,2,'差＝ロジ(12/8) −（SAP 12/8 − 12月の払出予定）。プラス＝SAPが少ない → その数だけ今後の払出を止める（まず12月の検品差異払出、残りは神戸会場の販売分の払出）。')
note(ws3,3,'マイナス＝SAPが多い → 追加で払い出す。①の戻し（I列）はこの「差」に含まれている。黄色セルに対応を記入してください。')
hd3=['No.','JAN','品目コード','品目名','ロジ 12/8\n(SAP単位)','SAP 12/8\n(合算)','うち梅田漏れ等\n（必ず払出）','うち12月の\n検品差異払出','SAP見込み\n(予定どおり払出)','差\n(ロジ−SAP見込み)',
     'うち東京差異\n(①の戻し分)','12月の検品差異払出を\n止める数','神戸の販売分から\n払い出さない数','追加で払い出す数','注意','対応方針（記入）','処理日・担当（記入）']
head(ws3,H,hd3,[5,15,20,38,11,11,12,12,12,11,11,13,13,11,40,26,16])
warn={'CX2509JKSBMCPA-SJ5':'海外出荷（SAP400）がロジでは約500の可能性。出荷実績を確認してから追加払出の数を決める',
      'CX2509JKSPOSC-KG5':'単位の件（指摘済み）を整理してから','CX2509JKSPOSC-SJ9':'単位の件（指摘済み）を整理してから',
      'CX2509JKSIRG-GO17':'神戸に引当済み。12月の差異払出を止めれば一致','CX2509JKSIRG-GE17':'差異2のうち1だけ払い出す（ロジに1個・神戸に引当済み）',
      'CX2509JKSIRG-GO15':'12月の差異払出を止めれば一致','CX2509JKSIRG-GE11':'原因不明（②参照）。追加払出は原因確認後',
      'CX2509JKSBBDG-KG5':'東京差異283＋3会場で実物が多い151−13','CX2509JKSBBDG-SJ9':'12月の差異払出69を止め、残り932を神戸の販売分で調整'}
r=H+1; k=1
for it in items:
    if it['logi'] is None: continue
    planned=it['more']+it['dec']
    gap=it['logi']-(it['sap']-planned)
    if gap==0: continue
    for i,x in enumerate([k,it['jan'],it['code'],it['name'],it['logi'],it['sap'],it['more'],it['dec']],1): ws3.cell(r,i,x)
    ws3.cell(r,9,f'=F{r}-G{r}-H{r}'); ws3.cell(r,10,f'=E{r}-I{r}')
    ws3.cell(r,11,(it['U']*it['p']) if it['code'] in confirmed else 0)
    ws3.cell(r,12,f'=IF(J{r}>0,MIN(J{r},H{r}),0)')
    ws3.cell(r,13,f'=IF(J{r}>0,J{r}-L{r},0)')
    ws3.cell(r,14,f'=IF(J{r}<0,-J{r},0)')
    ws3.cell(r,15,warn.get(it['code'],''))
    for c in range(1,18):
        cell=ws3.cell(r,c); cell.border=BD; cell.font=Font(name=F)
        if 5<=c<=14: cell.number_format=NUM
        if c==15: cell.alignment=Alignment(wrap_text=True,vertical='top')
    for c in (12,13,14): ws3.cell(r,c).font=Font(name=F,bold=True)
    for c in (16,17): ws3.cell(r,c).fill=IN
    r+=1; k+=1
# ロジに無い2品目：ロジの代わりの基準で同じ計算をする
special=[('なし（JLD保管）','CX2509JKSSKFINGER',name.get('CX2509JKSSKFINGER'),12000,sap.get('CX2509JKSSKFINGER',0),3600,30,0,
          '基準＝12,000（旧在庫は仙台で完売＝0、11月追加納品12,000はJLD保管）。梅田漏れ3,600＋3会場差異3セット（30個）を払い出すと基準と一致。東京差異3セットは清算の差異6セットに含まれるため、払い出す差異は差異ファイルの3セット。神戸の販売分は通常どおり払い出す。'),
         ('なし','CX2509JKSDTPCHCLP2',name.get('CX2509JKSDTPCHCLP2'),40,sap.get('CX2509JKSDTPCHCLP2',0),128,0,0,
          '基準＝セット相手の脱兎ポーチ入りクリップセット（CLP：SAP40＝ロジ40）。仙台の払出漏れ128を払い出すと一致。今後はCLPと同じ数（神戸の販売数・差異）を必ず同時に払い出す。')]
for jan,code,nm,base,sp,more_,dec_,u_,wtxt in special:
    for i,x in enumerate([k,jan,code,nm,base,sp,more_,dec_],1): ws3.cell(r,i,x)
    ws3.cell(r,9,f'=F{r}-G{r}-H{r}'); ws3.cell(r,10,f'=E{r}-I{r}'); ws3.cell(r,11,u_)
    ws3.cell(r,12,f'=IF(J{r}>0,MIN(J{r},H{r}),0)'); ws3.cell(r,13,f'=IF(J{r}>0,J{r}-L{r},0)'); ws3.cell(r,14,f'=IF(J{r}<0,-J{r},0)')
    ws3.cell(r,15,wtxt)
    for c in range(1,18):
        cell=ws3.cell(r,c); cell.border=BD; cell.font=Font(name=F)
        if 5<=c<=14: cell.number_format=NUM
        if c==15: cell.alignment=Alignment(wrap_text=True,vertical='top')
    ws3.cell(r,5).fill=PatternFill('solid',fgColor='EDEDED')
    for c in (16,17): ws3.cell(r,c).fill=IN
    r+=1; k+=1
end3=r-1
ws3.cell(r,4,'合計').font=Font(name=F,bold=True)
for c in (10,11,12,13,14):
    L=ws3.cell(H,c).column_letter; ws3.cell(r,c,f'=SUM({L}{H+1}:{L}{end3})').number_format=NUM
for c in range(1,18): ws3.cell(r,c).fill=TF; ws3.cell(r,c).border=BD; ws3.cell(r,c).font=Font(name=F,bold=True)
note(ws3,r+2,'※「神戸の販売分から払い出さない数」が神戸の販売数より多い場合は、次の払出（返送後の検品差異・MAPPA向け出荷など）に繰り越す。')
note(ws3,r+3,'※宿儺の指風お菓子・脱兎クリップのみはロジに無いため、灰色のE列にロジの代わりの基準（お菓子＝JLDの新規12,000／クリップのみ＝セット相手CLPの在庫40）を入れて同じ計算をしている。')
ws3.freeze_panes=f'E{H+1}'

wb.calculation=CalcProperties(fullCalcOnLoad=True)
out='/home/user/Antigravity-test/output/呪術廻戦展_ロジ差異確認リスト_1208.xlsx'
wb.save(out); print(out, 'sheet1 rows',end-H, 'sheet2 rows',end2-H)
