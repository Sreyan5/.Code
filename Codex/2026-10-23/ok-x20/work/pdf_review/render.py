import pdfplumber, sys
from PIL import Image, ImageDraw
pdf=pdfplumber.open(sys.argv[1])
pages=[0,1,2,3,4,8,9,10,16]
thumbs=[]
for i in pages:
    im=pdf.pages[i].to_image(resolution=70).original.convert('RGB')
    im.thumbnail((340,480))
    canvas=Image.new('RGB',(360,520),'white')
    canvas.paste(im,((360-im.width)//2,25))
    ImageDraw.Draw(canvas).text((10,5),f'Page {i+1}',fill='black')
    thumbs.append(canvas)
out=Image.new('RGB',(1080,1560),(220,220,220))
for j,im in enumerate(thumbs): out.paste(im,((j%3)*360,(j//3)*520))
out.save('work/pdf_review/contact.png')
