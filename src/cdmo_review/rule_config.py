"""Single user-editable rule catalog; no executable code in configuration."""
from pathlib import Path
import hashlib, json

DEFAULT_PATH=Path(__file__).resolve().parents[2]/'config/review-rules.json'
HANDLERS={'semantic','table_compare','table_calculate'}
KNOWN_IDS={'batch','cross_table','numeric','claim','caption','scope','bilingual','protocol'}

def load(path=DEFAULT_PATH):
    data=json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if not isinstance(data.get('version'),str) or not data['version'].strip():raise ValueError('version required')
    if not isinstance(data.get('aliases'),dict):raise ValueError('aliases must be an object')
    for dimension,aliases in data['aliases'].items():
        if not isinstance(dimension,str) or not isinstance(aliases,dict) or any(not isinstance(k,str) or not isinstance(v,str) or not k or not v for k,v in aliases.items()):raise ValueError('aliases: dimension -> {source: canonical}; strings required')
    ids=[]
    if not isinstance(data.get('rules'),list) or not data['rules']:raise ValueError('rules list required')
    for rule in data['rules']:
        if rule.get('id') not in KNOWN_IDS:raise ValueError('Unknown rule ID; a new algorithm requires code and tests')
        if type(rule.get('enabled')) is not bool:raise ValueError('enabled must be true/false')
        if rule.get('handler') not in HANDLERS:raise ValueError('Unsupported handler')
        expected={'cross_table':'table_compare','numeric':'table_calculate'}.get(rule['id'],'semantic')
        if rule['handler']!=expected:raise ValueError('Cannot change a rule algorithm by renaming its handler')
        for key in ('name','description','required_evidence'):
            if not isinstance(rule.get(key),str) or not rule[key].strip():raise ValueError(key+' required')
        ids.append(rule['id'])
    if len(set(ids))!=len(ids):raise ValueError('Duplicate rule IDs')
    return data

def fingerprint(data):return hashlib.sha256(json.dumps(data,ensure_ascii=False,sort_keys=True).encode()).hexdigest()
def active(data,has_protocol=True):return {r['id']:r['name'] for r in data['rules'] if r['enabled'] and (r['id']!='protocol' or has_protocol)}
def prompt(data):
    lines=[f"规则版本：{data['version']}；规则指纹：{fingerprint(data)}。关闭的规则不得宣称已执行。"]
    for r in data['rules']:
        if r['enabled']:lines.append(f"{r['id']}（{r['name']}）：{r['description']} 所需证据：{r['required_evidence']}")
    if data['aliases']:lines.append('已确认别名（只用于程序匹配，不改原文）：'+json.dumps(data['aliases'],ensure_ascii=False))
    return '\n'.join(lines)

if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser();parser.add_argument('--prompt',action='store_true');args=parser.parse_args()
    config=load();print(prompt(config) if args.prompt else f"规则有效：{config['version']}，启用{len(active(config))}项，SHA256={fingerprint(config)}")
