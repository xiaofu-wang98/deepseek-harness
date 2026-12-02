"""Explicit runtime allowlist; no archived implementation or personal credentials."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from datetime import datetime
import hashlib,json,re,subprocess
ROOT=Path(__file__).resolve().parents[1]
version=json.loads((ROOT/'package.json').read_text(encoding='utf-8'))['version']
files=['README.md','package.json','package-lock.json','requirements.txt','pyproject.toml','START.cmd','02_IMPORT_WORD.cmd',
       'config/company.example.json','config/review-rules.json','config/sop-rules.json',
       'scripts/start-harness.ps1','scripts/import-word.ps1','scripts/preprocess-light.py','scripts/package-release.py',
       'workspace/templates/sop/.gitkeep','docs/PLUGIN_INTEGRATION.md',
       'scripts/e2e_sop_dry_run.mjs','tests/test_cdmo_sop_engine.py','tests/sop_case_checks.py']
for optional in ('config/release-samples.json','docs/ADQC_VALIDATION.md'):
    if (ROOT/optional).is_file():
        files.append(optional)
for folder in ['src/cdmo_review','extensions/cdmo-review','extensions/adqc-upload','config/presets/cdmo-review','src/cdmo_sop','extensions/cdmo-sop']:
    files += [p.relative_to(ROOT).as_posix() for p in (ROOT/folder).rglob('*') if p.is_file() and '__pycache__' not in p.parts]
target=ROOT/'transfer'/('CDMO-'+version+'-'+datetime.now().strftime('%Y%m%d-%H%M%S')+'.zip')
target.parent.mkdir(exist_ok=True)
manifest={}
with ZipFile(target,'w',ZIP_DEFLATED) as z:
    for name in sorted(set(files)):
        data=(ROOT/name).read_bytes()
        if not name.endswith('.docx'):
            assert not re.search(rb'sk-[A-Za-z0-9_-]{20,}',data), 'Credential must not enter transfer package: '+name
        z.writestr(name,data);manifest[name]=hashlib.sha256(data).hexdigest()
    revision=subprocess.check_output(['git','rev-parse','HEAD'],cwd=ROOT,text=True).strip()
    modified=subprocess.check_output(['git','status','--short'],cwd=ROOT,text=True).splitlines()
    z.writestr('BUILD.json',json.dumps({'version':version,'revision':revision,'working_tree_modified':bool(modified),'sha256':manifest},indent=2))
with ZipFile(target) as z:
    assert z.testzip() is None
    assert not any(
        n.startswith(('archive/', 'workspace/input/', 'workspace/uploads/', 'workspace/output/', '.dsh-review-home/'))
        or n in ('config/local.env', 'config/company.json')
        or (n.startswith('workspace/templates/sop/') and n != 'workspace/templates/sop/.gitkeep')
        for n in z.namelist()
    )
print(target)
