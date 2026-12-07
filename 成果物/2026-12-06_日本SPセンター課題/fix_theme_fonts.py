import zipfile,sys,shutil,re
src=sys.argv[1]; tmp=src+'.tmp'
zin=zipfile.ZipFile(src); zout=zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED)
for it in zin.infolist():
    b=zin.read(it.filename)
    if it.filename.startswith('ppt/theme/'):
        s=b.decode('utf8')
        s=re.sub(r'(<a:majorFont><a:latin typeface="[^"]*"[^>]*/>)<a:ea typeface=""',r'\1<a:ea typeface="游ゴシック"',s)
        s=re.sub(r'(<a:minorFont><a:latin typeface="[^"]*"[^>]*/>)<a:ea typeface=""',r'\1<a:ea typeface="游ゴシック Light"',s)
        b=s.encode('utf8')
    if it.filename.startswith('ppt/charts/') and it.filename.endswith('.xml'):
        b=b.replace(b'typeface="Arial"','typeface="游ゴシック"'.encode('utf8'))
    zout.writestr(it,b)
zout.close(); shutil.move(tmp,src)
