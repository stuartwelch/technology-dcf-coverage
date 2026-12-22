"""Independent replication of each DCF: reads only typed inputs + forecast drivers, rebuilds FCFF, discounting,
terminal value and the equity bridge in plain Python, then compares with the workbook."""
import openpyxl,sys
from datetime import datetime
def n(x,d=None): return x if isinstance(x,(int,float)) and not isinstance(x,bool) else d
def run(path):
    b=openpyxl.load_workbook(path,data_only=True);I=b['Inputs'];C=b['Case Inputs'];W=b['WACC'];O=b['Operating Forecast'];D=b['Case DCF']
    N=int(I['B36'].value);px=I['B6'].value;sh=I['B7'].value;debt=I['B9'].value
    el=(I['B28'].value-I['B27'].value).days/365;mid=I['B26'].value
    beta=W['B6'].value
    if C['B37'].value=='Raw': beta=C['B38'].value*beta+1-C['B38'].value
    E=px*sh;Dv=W['B10'].value;ov=n(I['B15'].value)
    w=lambda bt:E/(E+Dv)*(W['B4'].value+bt*W['B5'].value)+Dv/(E+Dv)*W['B7'].value*(1-W['B8'].value)
    r0=ov if ov is not None else w(beta);tb=n(W['B20'].value);rt=ov if ov is not None else (w(tb) if tb is not None else r0)
    fade=n(C['B40'].value,0)
    out={}
    for case,row,gc,rc,wc in(('Bear',5,'B25','B26','B17'),('Base',19,None,None,'B16'),('Bull',33,'B27','B28','B18')):
        g=n(C[gc].value) if gc else None;g=I['B16'].value if g is None else g
        ro=n(C[rc].value) if rc else None;ro=I['B40'].value if ro is None else ro
        prev=I['B10'].value;cum=1;pv=0
        for t in range(1,N+1):
            c=openpyxl.utils.get_column_letter(t+2);v=lambda k:n(O[f'{c}{row+k}'].value,0)
            rev=v(0);ebit=O[f'{c}{row+7}'].value
            seg=[n(O[f'{c}{r}'].value) for r in {5:(65,66,67),19:(70,71,72),33:(75,76,77)}[row]]
            ebit=sum(seg) if None not in seg else rev*v(1)
            nop=ebit-max(0,ebit)*v(2)
            f=nop+rev*(v(3)-v(4))-(rev-prev)*v(5)+(O[f'{c}{row+6}'].value if n(O[f'{c}{row+6}'].value) is not None else n(O[f'{c}{ {5:50,19:54,33:58}[row]}'].value,0))
            r=r0+(rt-r0)*(max(0,t-5)/max(1,N-5) if fade==1 else 0)
            frac=1-el if t==1 else 1
            pv+=f*frac/(cum*(1+r)**(frac*(1-.5*mid)));cum*=(1+r)**frac;prev=rev
        tv=nop*(1+g)*(1-g/ro)/(rt-g);
        ptv=tv/(cum/(1+rt)**(.5*mid))
        eq=pv+ptv+I['B8'].value-debt+I['B19'].value-n(C['B14'].value,0)+n(C['B23'].value,0)
        k={'Bear':4,'Base':5,'Bull':6}[case]
        out[case]=(eq/sh,D[f'B{k}'].value,pv-D[f'D{k}'].value,ptv/(pv+ptv))
    return r0,W['B15'].value,out
if __name__=='__main__':
    import glob,os
    here=os.path.dirname(os.path.abspath(__file__))
    for p in sys.argv[1:] or sorted(glob.glob(os.path.join(here,'..','workbooks','*_DCF.xlsx'))):
        r0,wb,o=run(p);print(os.path.basename(p),f'WACC rebuilt {r0:.4%} | workbook {wb:.4%}')
        for k,v in o.items():print(f'   {k:<5} rebuilt ${v[0]:,.4f} | workbook ${v[1]:,.4f} | difference {v[0]-v[1]:+.6f}')
