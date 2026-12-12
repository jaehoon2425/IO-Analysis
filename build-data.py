import openpyxl as x,glob,json,shutil,pathlib,numpy as np
import sys
root=pathlib.Path(__file__).resolve().parent; src=pathlib.Path(sys.argv[1]); out={'year':2024,'priceBasis':'생산자가격','unit':'백만원','levels':{}}; checks={}
for level,tag,n in [('대분류','large',33),('중분류','medium',83),('소분류','small',165),('기본부문','basic',380)]:
 p=next(src.glob('*생산자가격_'+('통합' if tag!='basic' else '')+level+'.xlsx')); w=x.load_workbook(p,read_only=True,data_only=True); shutil.copy(p,root/'data'/f'io-2024-{tag}.xlsx')
 def rows(s):return list(s.values)
 r=rows(w['생산유발계수']); codes=[str(a) for a in r[4][2:2+n]]; names=r[5][2:2+n]; assert codes==[str(a[0]) for a in r[6:6+n]]
 def mat(s):
  rr=rows(w[s]); assert [str(a) for a in rr[4][2:2+n]]==codes; return np.array([[float(v or 0) for v in a[2:2+n]] for a in rr[6:6+n]])
 d,m,b,v,i=[mat(s) for s in ['국산투입계수(Ad)','수입투입계수(Am)','생산유발계수','부가가치유발계수','수입유발계수']]; sectors=[]
 labor={}; counts={}
 if tag!='basic':
  for typ,pattern in [('coeff','계수 및 유발인원'),('counts','취업자수')]:
   q=next(src.glob(f'*고용표_통합{level} - {pattern}*.xlsx')); shutil.copy(q,root/'data'/f'labor-2024-{tag}-{typ}.xlsx'); h=x.load_workbook(q,read_only=True,data_only=True); rr=rows(h['취업 및 고용유발계수(상품)' if typ=='coeff' else '취업자수 및 피용자수(상품)']); target=labor if typ=='coeff' else counts; target.update({str(a[0]):a[2:12] for a in rr[6:] if str(a[0]) in codes}); h.close(); assert len(target)==n,(level,typ,len(target))
 def top(a,j,k):return [{'code':codes[t],'name':names[t],'value':float(a[t,j])} for t in np.argsort(-a[:,j])[:k] if a[t,j]>0]
 for j,c in enumerate(codes):
  s=dict(code=c,name=names[j],productionMultiplier=float(b[:,j].sum()),valueAddedMultiplier=float(v[:,j].sum()),importMultiplier=float(i[:,j].sum()),domesticInputRatio=float(d[:,j].sum()),importInputRatio=float(m[:,j].sum()),domesticSuppliers=top(d,j,6),importSuppliers=top(m,j,6),productionImpacts=top(b,j,8),valueAddedImpacts=top(v,j,6),importImpacts=top(i,j,6))
  if labor:
   a=labor[c]; z=counts[c]; s.update(employmentMultiplier=a[8],employeeMultiplier=a[9],employmentHistory=[{'year':2020+k,'employment':a[2*k],'employee':a[2*k+1]} for k in range(5)],workers=z[8],employees=z[9])
  if abs(s['valueAddedMultiplier']+s['importMultiplier']-1)>1e-6:s['noDomesticOutput']=True
  sectors.append(s)
 out['levels'][level]={'sectors':sectors}; checks[level]={'count':n,'laborMatched':len(labor),'leontiefResidual':float(np.max(np.abs((np.eye(n)-d)@b-np.eye(n)))),'valueImportResidual':float(np.max(np.abs(v.sum(0)+i.sum(0)-1)))}; print(level,checks[level],flush=True); w.close()
json.dump(out,open(root/'data/industry-data.json','w'),ensure_ascii=False,allow_nan=False); json.dump(checks,open(root/'validation-report.json','w'),indent=2,ensure_ascii=False)
