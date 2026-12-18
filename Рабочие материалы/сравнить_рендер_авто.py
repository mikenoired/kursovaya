from pathlib import Path
from PIL import Image,ImageChops
p=Path(__file__).parent
a=p/'рендер_перемещения';b=p/'рендер_авто'
x=sorted(a.glob('*.png'));y=sorted(b.glob('*.png'))
assert len(x)==len(y)==36
for i,(one,two) in enumerate(zip(x,y),1):
 im1=Image.open(one).convert('RGB');im2=Image.open(two).convert('RGB')
 if im1.size!=im2.size or ImageChops.difference(im1,im2).getbbox(): print(i)
