from pathlib import Path
import pdfplumber
from PIL import Image,ImageDraw
p=pdfplumber.open('work/report/rendered/Contact_Directory_Stock_Tracker_Report.pdf')
root=Path('work/report/rendered'); imgs=[]
for i,page in enumerate(p.pages,1):
 im=page.to_image(resolution=90).original.convert('RGB')
 im.save(root/f'page-{i:02d}.png')
 imgs.append(im)
for group in range((len(imgs)+3)//4):
 subset=imgs[group*4:(group+1)*4]
 w,h=595,842
 sheet=Image.new('RGB',(w*2,h*2),(225,229,233))
 for j,im in enumerate(subset):
  im.thumbnail((w-20,h-35))
  canvas=Image.new('RGB',(w,h),'white'); canvas.paste(im,((w-im.width)//2,28))
  ImageDraw.Draw(canvas).text((10,7),f'Page {group*4+j+1}',fill='black')
  sheet.paste(canvas,((j%2)*w,(j//2)*h))
 sheet.save(root/f'sheet-{group+1}.png')
print('pages',len(imgs))
