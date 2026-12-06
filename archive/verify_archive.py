from pathlib import Path
import hashlib,json,zipfile

root=Path(__file__).resolve().parent
manifest=json.loads((root/'ARCHIVE_MANIFEST.json').read_text(encoding='utf-8'))
for split in manifest.get('multipart_files',[]):
    target=root/split['path']
    if not target.exists():
        temporary=target.with_name(target.name+'.assembling')
        digest=hashlib.sha256()
        with temporary.open('wb') as output:
            for part in split['parts']:
                source=root/part['path']
                part_hash=hashlib.sha256()
                assert source.stat().st_size==part['bytes'],f"Part size mismatch: {part['path']}"
                with source.open('rb') as stream:
                    for block in iter(lambda:stream.read(1024*1024),b''):
                        digest.update(block);part_hash.update(block);output.write(block)
                assert part_hash.hexdigest()==part['sha256'],f"Part checksum mismatch: {part['path']}"
        assert temporary.stat().st_size==split['bytes']
        assert digest.hexdigest()==split['sha256'],'Reassembled source checksum mismatch'
        temporary.replace(target)
        print(f"Reassembled: {split['path']}")

for item in manifest['files']:
    path=root/item['path']
    digest=hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda:stream.read(1024*1024),b''):digest.update(block)
    assert path.stat().st_size==item['bytes'],f"Size mismatch: {item['path']}"
    assert digest.hexdigest()==item['sha256'],f"SHA-256 mismatch: {item['path']}"
    if path.suffix=='.zip':
        with zipfile.ZipFile(path) as archive:
            bad=archive.testzip()
            assert bad is None,f'Corrupt ZIP: {path.name}: {bad}'
with zipfile.ZipFile(root/'original/preliminary-data.zip') as archive:
    files=[i for i in archive.infolist() if not i.is_dir()]
    assert len(files)==8080
    assert sum(i.filename.lower().endswith('.txt') for i in files)==8000
    assert sum(i.filename.lower().endswith('.xlsx') for i in files)==80
for version in manifest['selected_versions']:
    with zipfile.ZipFile(root/f'versions/{version}/submission.zip') as archive:
        names=[i.filename for i in archive.infolist() if not i.is_dir()]
        assert (len(names),sum(n.endswith('.docx') for n in names),sum(n.endswith('.xlsx') for n in names),sum(n.endswith('.png') for n in names))==(48,8,8,32)
print(f"Verified: {len(manifest['files'])} files; 8080 raw inputs; V5B/V19/V20 submissions.")
