import numpy as np, os
from PIL import Image, ImageFilter
from scipy import ndimage as ndi
D='/home/claude/work/RT_DIGITAL_FINAL_RELEASE_FIXED_REV4/'
OUT=D+'github_repo/rt-digital-samaji/web/assets/img/'; os.makedirs(OUT,exist_ok=True)
IDX=Image.open(D+'Design/index.png').convert('RGB'); DSH=Image.open(D+'Design/dashboard.png').convert('RGB')
MOB=Image.open(D+'Design/dashboard-menu utama.jpg').convert('RGB'); ST2=Image.open(D+'Design/card status2.png').convert('RGB'); ST1=Image.open(D+'Design/card status.png').convert('RGB')
def crop(img,box,k,scale=2.0,tol=26,bg=True,name=None,circle=False):
    b=[int(v*k) for v in box]; im=img.crop(b)
    im=im.resize((int(im.width*scale),int(im.height*scale)),Image.LANCZOS)
    a=np.asarray(im).astype(float); h,w,_=a.shape
    if circle:
        yy,xx=np.ogrid[:h,:w]; m=((xx-w/2)**2+(yy-h/2)**2)<=(min(w,h)/2-1)**2
        al=np.where(m,255,0).astype(np.uint8)
    elif bg:
        edge=np.concatenate([a[0],a[-1],a[:,0],a[:,-1]]); ref=np.median(edge,axis=0)
        dist=np.sqrt(((a-ref)**2).sum(2)); near=dist<tol
        lab,_=ndi.label(near); ids=set(lab[0])|set(lab[-1])|set(lab[:,0])|set(lab[:,-1]); ids.discard(0)
        bgm=np.isin(lab,list(ids)); bgm=ndi.binary_dilation(bgm,iterations=1)
        al=np.where(bgm,0,255).astype(np.uint8)
        al=np.asarray(Image.fromarray(al).filter(ImageFilter.GaussianBlur(0.8)))
    else: al=np.full((h,w),255,np.uint8)
    out=Image.fromarray(np.dstack([a.astype(np.uint8),al]),'RGBA')
    bb=out.getbbox()
    if bb and bg: out=out.crop(bb)
    out.save(OUT+name+'.png'); return out
k1=1024/896; k2=1536/1344; k3=768/768
# ===== INDEX =====
cols=[105,247,385,522,660,797]; r1=['iuran-saya','pengumuman','agenda','layanan-warga','umkm','security']; r2=['data-warga','rekap-iuran','aset','kegiatan','dokumentasi','pengaturan']
for c,n in zip(cols,r1): crop(IDX,(c-45,522,c+45,(592 if n=='security' else 600)),k1,2.2,name='q-'+n)
for c,n in zip(cols,r2): crop(IDX,(c-45,652,c+45,730),k1,2.2,name='q-'+n)
for i,(y0,y1) in enumerate([(875,952),(973,1050),(1071,1148)]): crop(IDX,(37,y0,143,y1),k1,2,bg=False,name='news%d'%(i+1))
for i,(y0,y1) in enumerate([(874,958),(970,1055),(1068,1152)]): crop(IDX,(745,y0,868,y1),k1,2.2,tol=22,name='ag%d'%(i+1))
crop(IDX,(30,10,112,92),k1,3,tol=45,name='logo-white')
hero=IDX.crop((int(400*k1),int(60*k1),1024,int(436*k1))); hero.save(OUT+'hero-family.png')
# ===== DASHBOARD sidebar & widgets (dashboard.png 1536x1024 -> disp 1344 => k2) =====
side=['home','iuran','agenda','lingkungan','umkm','musola','security','settings']; ys=[131,196,253,327,402,468,540,606]
for n,y in zip(side,ys): crop(DSH,(26,y-26,76,y+26),k2,2.6,tol=20,name='s-'+n)
crop(DSH,(60,718,125,775),k2,2.6,tol=18,name='help')
crop(DSH,(880,212,1012,330),k2,2,tol=18,name='w-megaphone')
crop(DSH,(938,420,1062,525),k2,2,tol=34,name='w-guard')
crop(DSH,(924,767,1068,847),k2,2,bg=False,name='w-env')
crop(DSH,(660,102,1344,185),k2,1.5,bg=False,name='w-house')
for i,c in enumerate([553,613,693-13+0,793-0]): pass
for i,cx in enumerate([553,637,720,794]): crop(DSH,(cx-37,238,cx+37,312),k2,2,circle=True,name='sal%d'%(i+1))
# ===== status =====
crop(ST1,(45,135,190,265),1,2.4,tol=18,name='st-due')
crop(ST2,(240,100,390,230),1,2,tol=18,name='st-wait')
crop(ST2,(245,250,365,370),1,2.2,tol=18,name='st-ok')
crop(ST2,(245,392,360,512),1,2.2,tol=18,name='st-guard')
# existing 3D icons copy
import shutil,glob
for f in glob.glob(D+'Design/3d-icons/*.png'): shutil.copy(f,OUT+'i-'+os.path.basename(f))
print(len(os.listdir(OUT)),'aset')
