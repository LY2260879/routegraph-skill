"""Offline regression tests. Run from the extension directory."""
import unittest
from compile_journal import HERE, read, prepare, from_content, compile_diagram, classify_scene_diagnostics

class JournalTests(unittest.TestCase):
    def setUp(self):
        self.spec = read(HERE/'J03.spec.json')
        self.sc = prepare(self.spec)

    def test_content_expands_all_examples(self):
        for key in ('J03',):
            spec = from_content(read(HERE/(key+'.content.json')))
            self.assertEqual(spec, read(HERE/(key+'.spec.json')))
            sc = prepare(spec)
            self.assertFalse(classify_scene_diagnostics(sc)['errors'])
            self.assertFalse(compile_diagram(sc, HERE/(key+'.scene.json'), {})['warnings'])
            self.assertEqual((len(sc['panels']),len(sc['edges']),len(sc['texts'])),(4,10,13))
            self.assertEqual(sc['canvas'],[1325,321])

    def test_reference(self):
        data = read(HERE/'J03.content.json')
        data['transferred_response'] = ['PM_{2.5}']
        ns = {n['id']:n for n in prepare(from_content(data))['nodes']}
        self.assertTrue(any(r['subscript'] and r['text']=='2.5' for r in ns['C4']['rich_text'][0]['runs']))
        self.assertEqual(ns['B1']['color'],ns['C4']['color'])
        self.assertNotEqual(ns['B1']['color'],ns['B2']['color'])
        self.assertEqual(self.sc['edge_styles']['model']['dash'],'solid')
        self.assertEqual(self.sc['edge_styles']['counterfactual']['dash'],'dash')
        self.assertEqual(self.sc['edge_styles']['trunk']['end'],'none')
        self.assertTrue(all(e['kind']=='connector' for e in self.sc['edges']))
        links = [(e['source']['node'], e['target']['node']) for e in self.sc['edges']]
        self.assertCountEqual(links,[('MA','A.port'),('MA','A4'),('MC','C.port'),('MC','C4'),('MA','B1'),
                                     ('B1','C4'),('MC','D.fork'),('D.fork','D1'),('D.fork','D2'),('B.in','B.out')])

    def test_distinct_models_shared_inputs(self):
        data = read(HERE/'J03.content.json')
        data['models'] = ['M1','M2']
        data['features'][0] = '新变量'
        ns = {n['id']:n['text'] for n in from_content(data)['tiers'][0]['nodes']}
        self.assertEqual([ns[k] for k in ('MA','MC','A1','C1')],['M1','M2','新变量','新变量'])

    def test_reject_reversed_transfer(self):
        link = next(e for e in self.spec['connections'] if e['id']=='transfer-B-C')
        link['source'],link['target'] = link['target'],link['source']
        with self.assertRaises(ValueError):
            prepare(self.spec)

    def test_reject_incomplete_comparison(self):
        data = read(HERE/'J03.content.json')
        data['second_comparison'].pop()
        with self.assertRaises(ValueError):
            from_content(data)

if __name__ == '__main__':
    unittest.main()
