import sys, json, tempfile, unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'src/cdmo_review'))
import rule_config

class ConfigTests(unittest.TestCase):
    def test_disabled_rule_and_changed_alias_change_snapshot(self):
        data=rule_config.load();before=rule_config.fingerprint(data)
        data['rules'][0]['enabled']=False;data['aliases']={'project':{'甲':'项目甲'}}
        self.assertNotIn('batch',rule_config.active(data));self.assertNotEqual(before,rule_config.fingerprint(data))
    def test_unknown_handler_rejected(self):
        data=rule_config.load();data['rules'][0]['handler']='shell'
        with tempfile.TemporaryDirectory() as folder:
            p=Path(folder)/'rules.json';p.write_text(json.dumps(data),encoding='utf-8')
            with self.assertRaises(ValueError):rule_config.load(p)
    def test_prompt_is_generated_from_catalog(self):
        data=rule_config.load();data['rules'][0]['description']='用户自己的说明'
        self.assertIn('用户自己的说明',rule_config.prompt(data))

if __name__=='__main__':unittest.main()
