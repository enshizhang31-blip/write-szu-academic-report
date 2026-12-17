import unittest,io,copy
from report_studio import review,brief,chart,read_data

class ReviewTest(unittest.TestCase):
    def setUp(self):
        self.p=dict(title='误差',sections=[dict(level=1,title='结果',text='本次实验中观察到两组数据存在差异，需要复核。')],
          rubric=[dict(task='条件',keywords='条件',points=10,section=0),dict(task='对照',points=30,section=-1)])
        self.c=dict(type='line',title='示例',y='速度',data='次数,甲,乙\n1,2,4\n3,4,5')
    def test_weighted(self):
        r=review(self.p)
        self.assertEqual((r['focus'],r['total'],r['covered']),([1,0],40,0))
        self.assertEqual(r['teacher'][0]['section'],-1)
        self.assertIn('R02　30 分',brief(self.p))
    def test_no_points(self):
        self.p['rubric']=[dict(task='结果',section=0)]
        self.assertEqual(review(self.p)['total'],0)
        self.assertEqual(review(self.p)['rows'][0]['state'],'缺依据')
        self.assertEqual(review(self.p)['focus'],[])
    def test_keywords_not_credit(self):
        r=self.p['rubric'][0]
        r['keywords']='观察'
        self.assertEqual(review(self.p)['mapped'],0)
        r['evidence']='记录第2行'
        self.assertEqual(review(self.p)['covered'],10)
    def test_no_auto_edit(self):
        self.p['sections'][0]['text']*=2
        self.p['sections'][0]['text']+='充分证明。'
        before=copy.deepcopy(self.p)
        data=review(self.p)
        self.assertEqual(len(data['language']),2)
        self.assertEqual(self.p,before)
    def test_reject_skipped_and_invalid(self):
        self.p['sections'][0]['level']=2
        with self.assertRaises(ValueError):review(self.p)
        self.p['sections'][0]['level']=1
        self.p['rubric'][0]['points']='NaN'
        with self.assertRaises(ValueError):review(self.p)
    def test_reject_invalid_chart_data(self):
        for bad in ['a,b\n1,NaN\n2,3','a,b\n1,2\n2,','a,b\n1,2\n2','a,b\n1,2\n2,inf']:
            with self.assertRaises(ValueError):read_data(dict(self.c,data=bad))
    def test_graph_formats(self):
        try:import matplotlib
        except ImportError:self.skipTest('optional matplotlib')
        from PIL import Image
        for style in ('line','bar','scatter'):
            c=dict(self.c,type=style)
            self.assertIn(b'<svg',chart(c,'svg'))
            with Image.open(io.BytesIO(chart(c))) as im:
                self.assertGreater(im.width,1500)
                self.assertAlmostEqual(im.info['dpi'][0],300,places=1)
