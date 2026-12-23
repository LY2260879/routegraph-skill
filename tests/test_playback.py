import copy
import sys
import tempfile
import unittest
import json
import queue
import threading
from pathlib import Path
from types import ModuleType, SimpleNamespace
from unittest.mock import MagicMock, patch

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts/reconstruction'))
from playback import plan_waves,read_units,perimeter,cursor_position


class PlaybackTests(unittest.TestCase):
    def setUp(self):
        self.units=[dict(index=i,name=str(i),bounds=[i/70,.2,(i+1)/70,.6]) for i in range(70)]

    def test_sequential_units_once_in_source_order(self):
        waves=plan_waves(self.units,batch_size=3)
        self.assertEqual(list(range(70)),[i for wave in waves for job in wave for i in job['indices']])
        self.assertEqual(24,len(waves))

    def test_instant_has_one_batch(self):
        waves=plan_waves(self.units,mode='instant')
        self.assertEqual(1,len(waves))
        self.assertEqual(list(range(70)),waves[0][0]['indices'])

    def test_swarm_covers_units_with_separate_cursors(self):
        for cursors in (2,12,30):
            waves=plan_waves(self.units,mode='swarm',cursors=cursors,max_waves=5)
            indices=[i for wave in waves for job in wave for i in job['indices']]
            self.assertEqual(list(range(70)),sorted(indices))
            self.assertLessEqual(len(waves),5)
            for wave in waves:
                lanes=[job['cursor'] for job in wave]
                self.assertEqual(len(lanes),len(set(lanes)))

    def test_swarm_lane_retains_local_source_order(self):
        waves=plan_waves(list(reversed(self.units)),mode='swarm',cursors=12)
        for cursor in range(12):
            indices=[i for wave in waves for job in wave if job['cursor']==cursor for i in job['indices']]
            self.assertEqual(sorted(indices),indices)

    def test_more_cursors_than_units_keeps_every_unit(self):
        waves=plan_waves(self.units[:2],mode='swarm',cursors=30)
        self.assertEqual([0,1],sorted(i for wave in waves for job in wave for i in job['indices']))

    def test_unit_groups_and_text_stay_atomic(self):
        path=ROOT/'assets/examples/reconstruction_workflow/workflow.pptx'
        manifest=read_units(path)
        self.assertIn('stage/reference',[u['name'] for u in manifest['units']])
        self.assertFalse(any(u['name']=='reference/title' for u in manifest['units']))

    def test_invalid_arguments_rejected(self):
        for kwargs in (dict(cursors=1),dict(batch_size=0),dict(max_waves=0),dict(mode='unknown'),dict(order='unknown')):
            with self.assertRaises(ValueError):plan_waves(self.units,**kwargs)
        with self.assertRaises(ValueError):plan_waves([])

    def test_top_to_bottom_workflow_order(self):
        units=[
            dict(index=0,name='panel/zone-z1',bounds=[.2,.10,.8,.45]),
            dict(index=1,name='panel/zone-z2',bounds=[.2,.52,.8,.92]),
            dict(index=2,name='panel/zonehdr-z1',bounds=[.2,.10,.8,.13]),
            dict(index=3,name='text/ZoneTitle_z1',bounds=[.22,.10,.78,.13]),
            dict(index=4,name='edge/e1',bounds=[.5,.25,.5,.31]),
            dict(index=5,name='edge/fb',bounds=[.7,.18,.9,.75],trace=[[.7,.75],[.9,.75],[.9,.18],[.7,.18]]),
            dict(index=6,name='node/B2',bounds=[.3,.60,.7,.76]),
            dict(index=7,name='node/A1',bounds=[.3,.16,.7,.25]),
            dict(index=8,name='node/A1__accent',bounds=[.3,.16,.31,.25]),
            dict(index=9,name='node/A2',bounds=[.3,.31,.7,.42]),
            dict(index=10,name='text/label-fb',bounds=[.91,.42,.99,.45]),
            dict(index=11,name='text/Title_Main',bounds=[.1,.02,.9,.07]),
        ]
        bindings=[
            dict(address=[4],end='source',target=[7],site=3),
            dict(address=[4],end='target',target=[9],site=1),
        ]
        waves=plan_waves(units,mode='progressive',batch_size=1,order='top-to-bottom',bindings=bindings)
        flat=[i for wave in waves for job in wave for i in job['indices']]
        self.assertEqual(list(range(len(units))),sorted(flat))
        names=[[units[i]['name'] for i in wave[0]['indices']] for wave in waves]
        pos=lambda n: next(k for k,grp in enumerate(names) if n in grp)
        self.assertEqual(0,pos('text/Title_Main'))
        self.assertLess(pos('panel/zone-z1'),pos('node/A1'))
        self.assertEqual(pos('node/A1'),pos('node/A1__accent'))
        self.assertLess(pos('node/A1'),pos('edge/e1'))
        self.assertLess(pos('edge/e1'),pos('node/A2'))
        self.assertLess(pos('node/A2'),pos('panel/zone-z2'))
        self.assertLess(pos('panel/zone-z2'),pos('node/B2'))
        self.assertLess(pos('node/B2'),pos('edge/fb'))
        self.assertEqual(pos('edge/fb'),pos('text/label-fb'))

    def test_left_to_right_and_auto_workflow_order(self):
        units=[
            dict(index=0,name='panel/stagezone-s1',bounds=[.02,.30,.30,.92]),
            dict(index=1,name='panel/stagezone-s2',bounds=[.40,.30,.70,.92]),
            dict(index=2,name='edge/e_s1',bounds=[.16,.44,.16,.50]),
            dict(index=3,name='node/N2',bounds=[.05,.50,.27,.62]),
            dict(index=4,name='node/N1',bounds=[.05,.34,.27,.44]),
            dict(index=5,name='node/N3',bounds=[.43,.34,.67,.44]),
            dict(index=6,name='node/stage_s2',bounds=[.40,.17,.70,.28]),
            dict(index=7,name='node/stage_s1',bounds=[.02,.17,.30,.28]),
            dict(index=8,name='text/Title_Main',bounds=[.05,.04,.95,.12]),
        ]
        waves=plan_waves(units,mode='progressive',batch_size=1,order='auto',canvas=[1260,410])
        names=[units[wave[0]['indices'][0]]['name'] for wave in waves]
        self.assertEqual(['text/Title_Main','node/stage_s1','panel/stagezone-s1','node/N1','edge/e_s1','node/N2',
                          'node/stage_s2','panel/stagezone-s2','node/N3'],names)

    def test_flow_ordered_swarm_keeps_atomic_cards_intact(self):
        units=[
            dict(index=0,name='panel/bg-P1',bounds=[.3,.2,.7,.3]),
            dict(index=1,name='panel/hdr-P1',bounds=[.3,.2,.7,.23]),
            dict(index=2,name='node/P1',bounds=[.3,.2,.7,.3]),
            dict(index=3,name='node/P1__icon_out',bounds=[.31,.24,.34,.27]),
            dict(index=4,name='node/P2',bounds=[.3,.5,.7,.6]),
            dict(index=5,name='node/P2__accent',bounds=[.3,.5,.31,.6]),
            dict(index=6,name='text/Title_Main',bounds=[.1,.02,.9,.08]),
        ]
        waves=plan_waves(units,mode='swarm',cursors=2,order='top-to-bottom')
        flat=[i for wave in waves for job in wave for i in job['indices']]
        self.assertEqual(list(range(len(units))),sorted(flat))
        jobs=[set(job['indices']) for wave in waves for job in wave]
        self.assertTrue(any({0,1,2,3}.issubset(j) for j in jobs))
        self.assertTrue(any({4,5}.issubset(j) for j in jobs))

    def test_cursor_trace_follows_object_boundary(self):
        for index in range(101):
            x,y=perimeter([.1,.2,.7,.8],index/100)
            self.assertTrue(.1-1e-9<=x<=.7+1e-9 and .2-1e-9<=y<=.8+1e-9)
            self.assertTrue(any(abs(v)<1e-9 for v in (x-.1,x-.7,y-.2,y-.8)))

    def test_cursor_follows_native_trace_endpoints(self):
        job=dict(trace=[[.1,.2],[.3,.6],[.7,.8]],bounds=[0,0,1,1])
        self.assertEqual((.1,.2),cursor_position(job,0))
        self.assertEqual((.7,.8),cursor_position(job,1))

    def test_overlay_initializes_physical_pixel_dpi_context(self):
        import ctypes
        sys.path.insert(0,str(ROOT/'scripts'))
        from progressive_pptx import enable_physical_pixels
        user32=MagicMock()
        with patch.object(ctypes,'windll',SimpleNamespace(user32=user32),create=True):
            enable_physical_pixels()
        self.assertEqual(ctypes.c_void_p(-4).value,user32.SetProcessDpiAwarenessContext.call_args.args[0].value)
        user32.SetThreadDpiAwarenessContext.assert_called_once()

    def test_clipboard_retry_requires_unchanged_object_count(self):
        sys.path.insert(0,str(ROOT/'scripts'))
        from progressive_pptx import copy_native_batch
        pythoncom=ModuleType('pythoncom')
        pythoncom.PumpWaitingMessages=MagicMock()
        original=MagicMock()
        slide=MagicMock()
        slide.Shapes.Count=0
        pasted=object()
        slide.Shapes.Paste.side_effect=[RuntimeError('clipboard not ready'),pasted]
        with patch.dict(sys.modules,{'pythoncom':pythoncom}),patch('time.sleep'):
            self.assertIs(pasted,copy_native_batch(original,slide))
        self.assertEqual(2,original.Copy.call_count)
        slide.Shapes.Count=1
        def partial_copy():
            slide.Shapes.Count=2
            raise RuntimeError('partial copy')
        slide.Shapes.Paste.side_effect=partial_copy
        with patch.dict(sys.modules,{'pythoncom':pythoncom}),patch('time.sleep'):
            with self.assertRaisesRegex(RuntimeError,'partial copy'):
                copy_native_batch(original,slide)

    def test_cleanup_failure_retains_report_and_signals_worker_completion(self):
        sys.path.insert(0,str(ROOT/'scripts'))
        from progressive_pptx import render
        pythoncom=ModuleType('pythoncom')
        pythoncom.CoInitialize=MagicMock()
        pythoncom.CoUninitialize=MagicMock()
        client=ModuleType('win32com.client')
        win32com=ModuleType('win32com')
        win32com.__path__=[]
        win32com.client=client
        source=MagicMock()
        source.Close.side_effect=RuntimeError('source close failed')
        app=MagicMock()
        app.Presentations.Open.return_value=source
        app.Presentations.Add.side_effect=RuntimeError('document creation failed')
        client.Dispatch=MagicMock(return_value=app)
        with tempfile.TemporaryDirectory() as temporary:
            directory=Path(temporary)
            args=SimpleNamespace(mode='instant',cursors=4,output_dir=directory,
                                 source_pptx=ROOT/'assets/examples/reconstruction_workflow/workflow.pptx',
                                 close_when_done=True)
            result={}
            events=queue.Queue()
            with patch.dict(sys.modules,{'pythoncom':pythoncom,'win32com':win32com,
                                        'win32com.client':client}):
                render(args,{'units':[]},[],events,threading.Event(),threading.Event(),result)
            report=json.loads((directory/'process.json').read_text(encoding='utf-8'))
            self.assertEqual('failed',report['status'])
            self.assertEqual('document creation failed',report['error'])
            self.assertEqual(['temporary source: source close failed'],report['cleanup_errors'])
            self.assertEqual(report,result['report'])
            self.assertEqual('error',events.get_nowait()['type'])
            pythoncom.CoUninitialize.assert_called_once_with()


if __name__=='__main__':unittest.main()
