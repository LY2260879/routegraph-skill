"""Build a native PowerPoint figure sequentially or with synchronized cursor waves."""
import argparse
import hashlib
import json
import math
from pathlib import Path
import queue
import sys
import threading
import time

sys.path.insert(0,str(Path(__file__).resolve().parent/'reconstruction'))
from playback import read_units, plan_waves, cursor_position
from verify import inspect_pptx


def enable_physical_pixels():
    """Use the same physical screen pixels as PowerPoint's view coordinate API."""
    import ctypes
    user32=ctypes.windll.user32
    context=ctypes.c_void_p(-4)  # DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2
    if hasattr(user32,'SetProcessDpiAwarenessContext'):
        user32.SetProcessDpiAwarenessContext(context)
        user32.SetThreadDpiAwarenessContext(context)


def view_rectangle(window, canvas):
    left=window.PointsToScreenPixelsX(0)
    top=window.PointsToScreenPixelsY(0)
    right=window.PointsToScreenPixelsX(canvas[0])
    bottom=window.PointsToScreenPixelsY(canvas[1])
    return [left,top,right-left,bottom-top]


def copy_native_batch(original, slide):
    import pythoncom
    for attempt in range(3):
        before=slide.Shapes.Count
        original.Copy()
        pythoncom.PumpWaitingMessages()
        time.sleep(.08*(attempt+1))
        try:
            return slide.Shapes.Paste()
        except Exception:
            if slide.Shapes.Count!=before or attempt==2:
                raise


def shape_at(copied, address):
    shape=copied[address[0]]
    for index in address[1:]:
        shape=shape.GroupItems.Item(index)
    return shape


def restore_bindings(copied, bindings):
    for item in bindings:
        if item['address'][0] not in copied or item['target'][0] not in copied:
            continue
        connector=shape_at(copied,item['address']).ConnectorFormat
        target=shape_at(copied,item['target'])
        if item['end']=='source':
            connector.BeginConnect(target,item['site'])
        else:
            connector.EndConnect(target,item['site'])


def record_gif(frame_paths, waves, output, frame_ms, swarm=False):
    from PIL import Image,ImageDraw
    from presentation_overlay import COLORS
    images=[]
    try:
        for index,path in enumerate(frame_paths):
            progress_steps=[.1,.5,.9] if swarm and index and index<=len(waves) else [None]
            for progress in progress_steps:
                with Image.open(path) as source:
                    image=source.convert('RGB')
                image.thumbnail((960,960))
                if progress is not None:
                    draw=ImageDraw.Draw(image)
                    for job in waves[index-1]:
                        px,py=cursor_position(job,progress)
                        x,y=px*image.width,py*image.height
                        color=COLORS[job['cursor']%len(COLORS)]
                        draw.polygon([(x,y),(x+4,y+20),(x+10,y+14),(x+17,y+23),(x+20,y+20),(x+14,y+11),(x+23,y+10)],fill=color,outline='white')
                        draw.text((x+22,y+17),str(job['cursor']+1),fill=color)
                images.append(image.quantize(colors=256))
                image.close()
        durations=[frame_ms]*len(images)
        durations[0]=500
        durations[-1]=1800
        images[0].save(output,save_all=True,append_images=images[1:],duration=durations,loop=0,disposal=2)
    finally:
        for image in images:
            image.close()


def render(args, manifest, waves, events, ready, cancel, result):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app=source=destination=None
    report=dict(status='running',mode=args.mode,execution='single COM worker, native copy batches, presentation cursor overlay',
                source=str(args.source_pptx),units=len(manifest['units']),cursors=args.cursors if args.mode=='swarm' else 1,steps=[])
    source_hash=hashlib.sha256(args.source_pptx.read_bytes()).hexdigest()
    frames=[]
    try:
        app=win32com.client.Dispatch('PowerPoint.Application')
        app.Visible=-1
        source=app.Presentations.Open(str(args.source_pptx),-1,0,0)
        destination=app.Presentations.Add(-1)
        destination.PageSetup.SlideWidth=manifest['canvas'][0]
        destination.PageSetup.SlideHeight=manifest['canvas'][1]
        # Copy the slide master, theme and background, then clear the new canvas.
        source.Slides.Item(args.slide).Copy()
        slide=destination.Slides.Paste(1).Item(1)
        for index in range(slide.Shapes.Count,0,-1):
            slide.Shapes.Item(index).Delete()
        window=destination.Windows.Item(1)
        window.WindowState=3
        window.ViewType=1
        window.View.GotoSlide(1)
        window.View.ZoomToFit=-1
        window.Activate()
        pythoncom.PumpWaitingMessages()
        rectangle=args.canvas_rect or view_rectangle(window,manifest['canvas'])
        if min(rectangle[2:])<=0:
            raise ValueError('PowerPoint returned an invalid slide screen rectangle')
        report['canvas_screen_rect']=rectangle
        if args.mode=='swarm':
            import win32gui
            caption=str(window.Caption)
            candidates=[]
            def find_window(hwnd,unused):
                if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd)=='PPTFrameClass' and win32gui.GetWindowText(hwnd).startswith(caption):
                    candidates.append(hwnd)
            win32gui.EnumWindows(find_window,None)
            if len(candidates)!=1:
                raise RuntimeError('Could not identify the new PowerPoint presentation window')
            events.put(dict(type='ready',rectangle=rectangle,owner=candidates[0]))
        if args.mode=='swarm' and not ready.wait(30):
            raise RuntimeError('Cursor overlay failed to initialize')
        if args.mode!='instant' and cancel.wait(args.start_delay):
            raise InterruptedError('Cancelled before drawing')
        width=args.preview_width
        height=round(width*manifest['canvas'][1]/manifest['canvas'][0])
        frame_dir=args.output_dir/'frames'
        if not args.live_only and args.mode!='instant':
            frame_dir.mkdir()
            path=frame_dir/'frame_0000.png'
            slide.Export(str(path),'PNG',width,height)
            frames.append(path)
        copied={}
        source_slide=source.Slides.Item(args.slide)
        started=time.perf_counter()
        for number,jobs in enumerate(waves,1):
            if cancel.is_set():
                raise InterruptedError('Cancelled between drawing waves')
            wait=args.duration/len(waves) if args.duration is not None else args.delay_ms/1000
            if args.mode=='instant':
                wait=0
            if args.mode=='swarm' and args.canvas_rect is None:
                rectangle=view_rectangle(window,manifest['canvas'])
                events.put(dict(type='alignment',rectangle=rectangle))
            events.put(dict(type='wave',jobs=jobs,seconds=wait,number=number,total=len(waves)))
            if args.mode=='swarm' and cancel.wait(wait):
                raise InterruptedError('Cancelled before the next native batch')
            indices=sorted(index for job in jobs for index in job['indices'])
            for index in indices:
                if index in copied:
                    raise RuntimeError('Drawing unit scheduled twice')
            originals=source_slide.Shapes.Range(tuple(index+1 for index in indices))
            pasted_range=copy_native_batch(originals,slide)
            if pasted_range.Count!=len(indices):
                raise RuntimeError('Native batch size differs from the scheduled units')
            for position,index in enumerate(indices,1):
                original=source_slide.Shapes.Item(index+1)
                pasted=pasted_range.Item(position)
                pasted.Name=manifest['units'][index]['name']
                pasted.Left=original.Left
                pasted.Top=original.Top
                copied[index]=pasted
            restore_bindings(copied,manifest['bindings'])
            # Reestablish source stacking after every spatial batch.
            for index in sorted(copied):
                copied[index].ZOrder(0)
            pythoncom.PumpWaitingMessages()
            if frames:
                path=frame_dir/f'frame_{number:04d}.png'
                slide.Export(str(path),'PNG',width,height)
                frames.append(path)
            report['steps'].append(dict(wave=number,indices=indices,completed=len(copied),actual_objects=slide.Shapes.Count))
            events.put(dict(type='progress',completed=len(copied),total=len(manifest['units'])))
            if args.mode=='progressive':
                target=started+args.duration*number/len(waves) if args.duration is not None else time.perf_counter()+wait
                if cancel.wait(max(0,target-time.perf_counter())):
                    raise InterruptedError('Cancelled between native batches')
        report['actual_construction_seconds']=time.perf_counter()-started
        if len(copied)!=len(manifest['units']) or slide.Shapes.Count!=len(copied):
            raise RuntimeError('Final drawing unit inventory differs')
        final=args.output_dir/'progressive.pptx'
        destination.SaveAs(str(final),24)
        slide.Export(str(args.output_dir/'final.png'),'PNG',width,height)
        actual=inspect_pptx(final)
        if any(actual['counts'][key]!=value for key,value in manifest['counts'].items()) or sorted(manifest['texts'])!=sorted(actual['texts']) or manifest['arrow_shapes']!=actual['arrow_shapes']:
            raise RuntimeError('Native source/output object, text or arrow inventories differ')
        rebuilt=read_units(final)
        if [u['name'] for u in rebuilt['units']]!=[u['name'] for u in manifest['units']]:
            raise RuntimeError('Final stacking order differs from the source')
        if rebuilt['bindings']!=manifest['bindings']:
            raise RuntimeError('Final native connector bindings differ from the source')
        for original,added in zip(manifest['units'],rebuilt['units']):
            if max(abs(a-b)*manifest['canvas'][i%2] for i,(a,b) in enumerate(zip(original['bounds'],added['bounds'])))>1:
                raise RuntimeError('Final native object bounds differ from the source')
        if hashlib.sha256(args.source_pptx.read_bytes()).hexdigest()!=source_hash:
            raise RuntimeError('Source presentation changed')
        report.update(status='complete',counts=actual['counts'],source_unchanged=True,frames=len(frames),
                      verification=['native object and text inventories','native endpoint arrow styles',
                                    'original stacking order','connector bindings and sites','native object bounds'])
        if frames:
            record_gif(frames,waves,args.output_dir/'build.gif',args.frame_ms,args.mode=='swarm')
        result['pptx']=str(final)
    except Exception as error:
        import traceback
        report.update(status='cancelled' if isinstance(error,InterruptedError) else 'failed',error=str(error))
        report['traceback']=traceback.format_exc()
        if destination is not None:
            try:
                destination.SaveAs(str(args.output_dir/'partial.pptx'),24)
            except Exception as save_error:
                report['partial_save_error']=str(save_error)
    finally:
        cleanup_errors=[]
        if source is not None:
            try:
                source.Saved=-1
                source.Close()
            except Exception as error:
                cleanup_errors.append('temporary source: '+str(error))
        if destination is not None and args.close_when_done:
            try:
                destination.Saved=-1
                destination.Close()
            except Exception as error:
                cleanup_errors.append('destination: '+str(error))
        if cleanup_errors:
            report['cleanup_errors']=cleanup_errors
        try:
            (args.output_dir/'process.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
        finally:
            result['report']=report
            events.put(dict(type='done' if report['status']=='complete' else 'error'))
            pythoncom.CoUninitialize()


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source-pptx',type=Path,required=True)
    parser.add_argument('--output-dir',type=Path,required=True)
    parser.add_argument('--slide',type=int,default=1)
    parser.add_argument('--mode',choices=['instant','progressive','swarm'],default='progressive')
    parser.add_argument('--batch-size',type=int,default=1)
    parser.add_argument('--cursors',type=int,default=12)
    timing=parser.add_mutually_exclusive_group()
    timing.add_argument('--duration',type=float)
    timing.add_argument('--delay-ms',type=int,default=100)
    parser.add_argument('--start-delay',type=float,default=3)
    parser.add_argument('--max-waves',type=int,default=60)
    parser.add_argument('--frame-ms',type=int,default=250)
    parser.add_argument('--preview-width',type=int,default=1280)
    parser.add_argument('--live-only',action='store_true')
    parser.add_argument('--close-when-done',action='store_true')
    parser.add_argument('--canvas-rect',type=float,nargs=4)
    parser.add_argument('--validate-only',action='store_true')
    args=parser.parse_args()
    values=[args.start_delay,args.duration if args.duration is not None else 0]
    if not all(math.isfinite(value) for value in values) or not 0<=args.start_delay<=60 or args.duration is not None and not 0<args.duration<=3600:
        parser.error('Start delay must be 0..60 and duration must be positive and at most 3600')
    if not 0<=args.delay_ms<=60000 or not 20<=args.frame_ms<=10000 or not 320<=args.preview_width<=3840 or args.slide<1:
        parser.error('Invalid timing, preview width or slide number')
    if args.canvas_rect and (not all(math.isfinite(v) for v in args.canvas_rect) or min(args.canvas_rect[2:])<=0):
        parser.error('canvas-rect requires finite x y and positive width height')
    args.source_pptx=args.source_pptx.expanduser().resolve()
    manifest=read_units(args.source_pptx,args.slide)
    waves=plan_waves(manifest['units'],args.mode,args.cursors,args.batch_size,args.max_waves)
    args.output_dir=args.output_dir.expanduser().resolve()
    args.output_dir.mkdir(parents=True,exist_ok=False)
    (args.output_dir/'schedule.json').write_text(json.dumps(dict(manifest=manifest,waves=waves),ensure_ascii=False,indent=2),encoding='utf-8')
    if args.validate_only:
        print(f'Validated {len(manifest["units"])} native units, {len(waves)} batches')
        return
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        parser.error('PowerPoint playback requires pywin32 in this Python environment')
    if not args.live_only and args.mode!='instant':
        import PIL.Image
    events,ready,cancel,result=queue.Queue(),threading.Event(),threading.Event(),{}
    overlay=None
    if args.mode=='swarm':
        enable_physical_pixels()
        from presentation_overlay import PresentationOverlay
        overlay=PresentationOverlay(events,cancel,ready)
    worker=threading.Thread(target=render,args=(args,manifest,waves,events,ready,cancel,result))
    worker.start()
    try:
        if overlay:
            overlay.run()
        while worker.is_alive():
            worker.join(.1)
    except KeyboardInterrupt:
        cancel.set()
        worker.join()
    report=result.get('report',{})
    if report.get('status')!='complete':
        raise SystemExit(report.get('error','Playback worker failed'))
    print(f'Saved native PPTX, PNG and process report in {args.output_dir}')


if __name__=='__main__':
    main()
