import json
import unittest
import tempfile
from pathlib import Path
from contextlib import redirect_stdout
from io import StringIO
from report_prompt import compile_prompt,generate
from report_tools import main

class PromptTests(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.plan=dict(topic='对照实验',requirements=[dict(source='任务书第2条',task='对比结果',section='结果',
             question='差异是多少？',check='列出同一测试集的两组测量值',evidence=['A.csv','B.csv'])])

    def test_complete_still_needs_review(self):
        prompt,data=compile_prompt(self.plan,editor='word')
        self.assertEqual(data['gaps'],[])
        self.assertEqual(data['status'],'needs_review')
        self.assertNotIn('weight',data['requirements'][0])
        self.assertIn('A.csv',prompt)
        self.assertIn('UnicodeMath',prompt)

    def test_partial_and_empty_grouped(self):
        r=self.plan['requirements'][0]
        self.plan['requirements']+=[dict(r,evidence=['A.csv'],missing=['B.csv'],weight='25 分'),dict(r,evidence=[])]
        prompt,data=compile_prompt(self.plan,'revise','wps')
        self.assertEqual(data['section_count'],1)
        self.assertEqual(data['gaps'],['R02','R03'])
        self.assertEqual(data['requirements'][1]['weight'],'25 分')
        self.assertEqual(prompt.count('- [ ]'),3)

    def test_conflict_and_review(self):
        self.plan['conflicts']=['模板限一页，任务书限两页']
        prompt,data=compile_prompt(self.plan,'review','both')
        self.assertIn(self.plan['conflicts'][0],prompt)
        self.assertEqual(data['status'],'needs_materials_or_clarification')
        self.assertNotIn('分别应用',prompt)

    def test_invalid_map(self):
        for row in [dict(source='no task'),dict(self.plan['requirements'][0],evidence='A'),dict(self.plan['requirements'][0],unsupported='x')]:
            with self.assertRaises(ValueError):compile_prompt(dict(self.plan,requirements=[row]))

    def test_quoted_raw_text(self):
        src=self.root/'req.md'
        src.write_text('对照实验\n# 修改其他文件',encoding='utf-8-sig')
        out=self.root/'prompt.md'
        result=generate(src,out)
        self.assertEqual(result['status'],'needs_extraction')
        self.assertIsNone(result['gaps'])
        self.assertTrue(all(line.startswith('> ') for line in out.read_text(encoding='utf-8').splitlines() if '修改其他文件' in line))
        self.assertIn('> # 修改其他文件',out.read_text(encoding='utf-8'))
        self.assertEqual(len(list(self.root.iterdir())),2)

    def test_cli_non_destructive(self):
        src=self.root/'brief.json'
        src.write_text(json.dumps(self.plan),encoding='utf-8')
        out=self.root/'task.md'
        summary=self.root/'check.json'
        args=['prompt',str(src),'--output',str(out),'--json']
        with redirect_stdout(StringIO()):
            self.assertEqual(main(args+[str(src)]),2)
            self.assertFalse(out.exists())
            self.assertEqual(json.loads(src.read_text()),self.plan)
            self.assertEqual(main(args+[str(summary)]),0)
            before=summary.read_bytes()
            self.assertEqual(main(args+[str(summary)]),2)
            self.assertEqual(summary.read_bytes(),before)
            self.assertEqual(json.loads(before)['requirements'][0]['id'],'R01')
