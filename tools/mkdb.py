# Tạo db.json từ file Excel Sapo: python3 -I tools/mkdb.py <file.xlsx> <dd/mm/yyyy>
# Tìm cột theo TÊN (Sapo hay đổi thứ tự/thêm cột). Tồn kho = HN + Q2 (2 kho thật).
# KHÔNG bao giờ ghi giá vốn vào db.json – app là trang web công khai.
import openpyxl,json,time,warnings,sys
warnings.filterwarnings('ignore')
rows=list(openpyxl.load_workbook(sys.argv[1],read_only=True).active.iter_rows(values_only=True))
h=[str(x or '').strip() for x in rows[0]]
def col(pred,what):
    c=[i for i,x in enumerate(h) if pred(x)]
    assert len(c)==1, 'Không tìm thấy đúng 1 cột %s trong %s' % (what,h)
    return c[0]
cT=col(lambda x:x.startswith('Tên sản phẩm'),'Tên sản phẩm')
cS=col(lambda x:x.startswith('Mã SKU'),'Mã SKU')
cI=col(lambda x:x.startswith('Ảnh'),'Ảnh')
cG=col(lambda x:'Giá bán lẻ' in x,'Giá bán lẻ')
cK=[col(lambda x,k=k:x.startswith('LC_'+k+'_Tồn kho'),'Tồn kho '+k) for k in ('HN','Q2')]
n=lambda v: int(float(v or 0))
last=''; items={}
for r in rows[1:]:
    sku=str(r[cS] or '').strip().upper()
    if not sku: continue
    t=str(r[cT] or '').strip() or last; last=t
    items[sku]={'t':t,'g':n(r[cG]),'i':str(r[cI] or '').strip(),'s':sum(n(r[c]) for c in cK)}
d=sys.argv[2]
json.dump({'date':d,'ts':int(time.time()*1000),'source':'Sapo export '+d.replace('/','.'),'items':items},open('db.json','w',encoding='utf-8'),ensure_ascii=False,separators=(',',':'))
print(len(items), sum(1 for v in items.values() if v['s']>0), 'in stock')
