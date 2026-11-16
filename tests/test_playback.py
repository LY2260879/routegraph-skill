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
        for kwargs in (dict(cursors=1),dict(batch_size=0),dict(max_waves=0),dict(mode='unknown')):
            with self.assertRaises(ValueError):plan_waves(self.units,**kwargs)
        with self.assertRaises(ValueError):plan_waves([])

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
