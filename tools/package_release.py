import hashlib
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

ROOT=Path(__file__).resolve().parents[1]
SKILL=ROOT/'skills/dachuang-word'
EXCLUDED={'build','dist','__pycache__','.git'}
ALLOWED={'.md','.py','.ps1','.json','.yaml','.xml','.docx','.pdf','.png'}


def files(base):
    for path in sorted(base.rglob('*')):
        rel=path.relative_to(base)
        if any(x in EXCLUDED for x in rel.parts) or not path.is_file():continue
        if path.is_symlink():raise ValueError('不打包符号链接')
        if path.suffix not in ALLOWED and path.name not in ('VERSION','LICENSE','.gitignore','.gitkeep'):raise ValueError('未识别文件：'+str(rel))
        if path.suffix=='.pdf' and rel.as_posix()!='examples/demo/示例申报书.pdf':raise ValueError('只打包验收过的示例 PDF')
        yield path


def main():
    version=(ROOT/'VERSION').read_text().strip()
    for name in ('VALIDATION.md','examples/demo/示例申报书.pdf','examples/demo/示例申报书.docx'):
        if not (ROOT/name).is_file():raise ValueError('缺少已验收文件：'+name)
    out=ROOT/'dist';out.mkdir(exist_ok=True);archives=[]
    for base,name in ((ROOT,'dachuang-word-kit'),(SKILL,'dachuang-word')):
        dest=out/f'{name}-v{version}.zip'
        with ZipFile(dest,'w',ZIP_DEFLATED,compresslevel=9) as z:
            for path in files(base):z.write(path,f'{name}/{path.relative_to(base).as_posix()}')
        archives.append(dest);print(dest)
    (out/'SHA256SUMS.txt').write_text(''.join(hashlib.sha256(p.read_bytes()).hexdigest()+'  '+p.name+'\n' for p in archives),encoding='utf-8')


if __name__=='__main__':main()
