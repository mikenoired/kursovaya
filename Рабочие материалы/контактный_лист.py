from PIL import Image,ImageDraw
from pathlib import Path
folder=Path(__file__).parent/'рендер_формы'
files=sorted(folder.glob('стр-*.png'))
print('pages:',len(files))
for k in range((len(files)+8)//9):
 canvas=Image.new('RGB',(2100,3000),'#dddddd')
 for i,f in enumerate(files[k*9:k*9+9]):
  im=Image.open(f).convert('RGB');im.thumbnail((680,950));x=(i%3)*700;y=(i//3)*1000
  canvas.paste(im,(x,y+30));ImageDraw.Draw(canvas).text((x+10,y+5),f.name,fill='black')
 canvas.save(folder/('лист'+str(k)+'.jpg'),quality=85)
