from pathlib import Path
import shutil
root=Path(__file__).resolve().parent.parent
out=root/'android/app/src/main/assets'
if out.exists(): shutil.rmtree(out)
out.mkdir(parents=True)
# Package public web content only, including the agency and every internal route.
for name in ['office','assets','sites','anuncie']:
    shutil.copytree(root/name,out/name)
for source in root.iterdir():
    if source.is_file() and source.suffix in {'.html','.css','.js','.txt','.xml'}:
        shutil.copy(source,out/source.name)
print('Complete public website and Office tools packaged for Android')
