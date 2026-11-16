"""Animated presentation cursors over the PowerPoint slide, with mouse-through input."""
import queue
import time
import tkinter as tk

from reconstruction.playback import cursor_position

COLORS = ['#38BDF8','#A78BFA','#FB7185','#34D399','#FBBF24','#F472B6',
          '#22D3EE','#818CF8','#FB923C','#A3E635','#E879F9','#2DD4BF']


class PresentationOverlay:
    def __init__(self, events, cancel, ready):
        import win32api
        import win32gui
        self.win32api,self.win32gui = win32api,win32gui
        self.events,self.cancel,self.ready = events,cancel,ready
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.overrideredirect(True)
        self.root.title('RouteGraph presentation cursors')
        self.root.configure(bg='#010203')
        self.root.attributes('-transparentcolor','#010203')
        self.root.attributes('-topmost',True)
        self.screen = [win32api.GetSystemMetrics(i) for i in (76,77,78,79)]
        x,y,w,h = self.screen
        self.root.geometry(f'{w}x{h}+0+0')
        self.canvas = tk.Canvas(self.root,bg='#010203',highlightthickness=0)
        self.canvas.pack(fill='both',expand=True)
        self.root.update_idletasks()
        self.hwnd = win32gui.GetParent(self.root.winfo_id())
        style = win32gui.GetWindowLong(self.hwnd,-20)
        win32gui.SetWindowLong(self.hwnd,-20,style | 0x80000 | 0x20 | 0x08000000 | 0x80)
        win32gui.SetWindowPos(self.hwnd,-1,x,y,w,h,0x0010)
        self.root.protocol('WM_DELETE_WINDOW',self.close)
        self.jobs = []
        self.rectangle = None
        self.owner = None
        self.started = time.perf_counter()
        self.seconds = 1
        self.status = 'Preparing PowerPoint'
        self.deadline = None
        self.finished = False
        win32api.GetAsyncKeyState(0x1B)

    def receive(self):
        while True:
            try:
                event = self.events.get_nowait()
            except queue.Empty:
                return
            if event['type']=='ready':
                self.rectangle,self.owner = event['rectangle'],event['owner']
                self.root.deiconify()
                self.status='Starting'
                self.ready.set()
            elif event['type']=='wave':
                self.jobs=event['jobs']
                self.started=time.perf_counter()
                self.seconds=max(.05,event['seconds'])
                self.status=f"Wave {event['number']} / {event['total']}"
            elif event['type']=='alignment':
                self.rectangle=event['rectangle']
            elif event['type']=='progress':
                self.status=f"{event['completed']} / {event['total']} native units"
            elif event['type'] in {'done','error'}:
                self.jobs=[]
                self.status='Complete' if event['type']=='done' else 'Stopped - see process.json'
                self.finished=True
                self.deadline=time.perf_counter()+2

    def tick(self):
        self.receive()
        now=time.perf_counter()
        if self.win32api.GetAsyncKeyState(0x1B) & 0x8001 or self.deadline and now>=self.deadline:
            self.close()
            return
        self.canvas.delete('frame')
        foreground=self.win32gui.GetForegroundWindow()
        if self.rectangle and foreground in (self.owner,self.hwnd):
            left,top,width,height=self.rectangle
            left-=self.screen[0]
            top-=self.screen[1]
            progress=min(1,(now-self.started)/self.seconds)
            for job in self.jobs:
                color=COLORS[job['cursor']%len(COLORS)]
                px,py=cursor_position(job,progress)
                x,y=left+px*width,top+py*height
                self.canvas.create_polygon(x,y,x+4,y+21,x+10,y+15,x+16,y+24,x+20,y+21,
                                           x+14,y+12,x+24,y+10,fill=color,outline='white',width=1,tags='frame')
                self.canvas.create_rectangle(x+22,y+22,x+90,y+42,fill=color,outline='',tags='frame')
                self.canvas.create_text(x+56,y+32,text=f'DRAW {job["cursor"]+1:02}',font=('Segoe UI',9,'bold'),tags='frame')
            self.canvas.create_rectangle(left,top-29,left+440,top-3,fill='#172033',outline='',tags='frame')
            self.canvas.create_text(left+12,top-16,text='RouteGraph  |  '+self.status+'  |  Esc stops',
                                    anchor='w',fill='white',font=('Segoe UI',10),tags='frame')
        self.root.after(16,self.tick)

    def close(self):
        if not self.finished:
            self.cancel.set()
        self.ready.set()
        self.root.destroy()

    def run(self):
        self.tick()
        self.root.mainloop()
