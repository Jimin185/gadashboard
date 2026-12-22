FEE=1.15; AOV=38000
# (매체, 퍼널, 15억 청구, 10억 청구, CPM, CTR, CVR or None)
M=[("네이버 NOSP","인지",2.3,1.0,4000,.004,None),
   ("유튜브 (PPL 게재위치·인스트림)","인지",1.5,0.8,6000,.003,None),
   ("네이버 검색 (쇼핑·파워링크·브랜드)","고려·방문",1.6,1.5,12000,.03,.05),
   ("구글 검색 · PMax","고려·방문",1.0,0.9,8000,.02,.03),
   ("메타 파트너십 광고","고려·방문",4.4,2.8,6000,.013,.03),
   ("메타 어드밴티지+","고려·방문",1.3,1.0,8000,.015,.04),
   ("카카오 (비즈보드·카탈로그)","고려·방문",0.7,0.4,3000,.006,.02),
   ("구글 디맨드젠 · 쇼츠","구매",0.8,0.5,4000,.008,.015),
   ("네이버 GFA","구매",0.8,0.5,3000,.006,.018),
   ("네이버 애드부스트","구매",0.6,0.6,4000,.008,.025)]
def run(col, ctrk=1, cvrk=1, aov=AOV):
    imp=clk=buy=sales=med=salesmed=0
    rows=[]
    for n,f,b15,b10,cpm,ctr,cvr in M:
        bill=(b15 if col==15 else b10)*1e8; m=bill/FEE
        i=m/cpm*1000; c=i*ctr*ctrk
        b=c*cvr*cvrk if cvr else 0
        imp+=i; clk+=c; buy+=b; med+=m
        if cvr: sales+=b*aov; salesmed+=m
        rows.append((n,f,bill,m,i,c,b))
    return dict(imp=imp,clk=clk,buy=buy,sales=sales,med=med,salesmed=salesmed,rows=rows)
for col in (15,10):
    r=run(col); print(f"== {col}억: 노출 {r['imp']/1e8:.2f}억 클릭 {r['clk']/1e4:.0f}만 구매 {r['buy']:,.0f} 매출 {r['sales']/1e8:.1f}억 판매매체비 {r['salesmed']/1e8:.2f}억 ROAS {r['sales']/r['salesmed']:.0%} 전체 {r['sales']/r['med']:.0%} 수수료포함 {r['sales']/(r['med']*FEE):.0%} CPA {r['salesmed']/r['buy']:,.0f}")
    for sc,(a,b_,aov) in {'보수':(.85,.8,32000),'목표':(1.1,1.2,42000)}.items():
        x=run(col,a,b_,aov); print(f"   {sc}: 구매 {x['buy']:,.0f} 매출 {x['sales']/1e8:.1f}억 ROAS {x['sales']/x['salesmed']:.0%} 전체 {x['sales']/x['med']:.0%} 수수료포함 {x['sales']/(x['med']*FEE):.0%} CPA {x['salesmed']/x['buy']:,.0f}")
r=run(10)
fun={}
for n,f,bill,m,i,c,b in r['rows']:
    fun[f]=fun.get(f,0)+bill
    print(f"{n:28s} {f:6s} 청구 {bill/1e8:.1f}억 매체비 {m/1e8:.2f}억 노출 {i/1e4:,.0f}만 클릭 {c:,.0f} 구매 {b:,.0f}")
print({k:round(v/1e8,1) for k,v in fun.items()})
