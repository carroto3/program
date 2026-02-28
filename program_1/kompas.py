import math
import os
import time
import win32com.client
from win32com.client import gencache

class Style:
    MAIN = 1
    THIN = 2
    AXIAL = 3
    DASHED = 4

class Kompas:
    _instance = None
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
            cls._instance._initialized = False
        return cls._instance
    def __init__(self):
        if self._initialized:
            return
        self.app7 = None
        self.app5 = None
        self._initialized = True
    def connect(self):
        print("[Connecting KOMPAS]...")
        try:
            self.app7 = gencache.EnsureDispatch("Kompas.Application.7")
        except Exception:
            self.app7 = win32com.client.Dispatch("Kompas.Application.7")
        self.app7.Visible = True
        self.app7.HideMessage = 1
        time.sleep(1)
        try:
            self.app5 = win32com.client.Dispatch("Kompas.Application.5")
            print("  OK: API7 + API5")
        except Exception:
            self.app5 = None
        return self
    def get_doc2d(self):
        if self.app5:
            return self.app5.ActiveDocument2D
        return None
    def create_drawing(self):
        if self.app7 is None:
            self.connect()
        doc = self.app7.Documents.Add(1)
        time.sleep(0.5)
        return doc

_kompas = None

def get_kompas():
    global _kompas
    if _kompas is None:
        _kompas = Kompas()
        _kompas.connect()
    return _kompas

class Drawing:
    def __init__(self, name="drawing", directory=None):
        self.name = name
        if directory is None:
            self.directory = os.path.join(os.path.expanduser("~"), "Desktop")
        else:
            self.directory = directory
        self.kompas = get_kompas()
        print("[Creating drawing]", name)
        self.doc = self.kompas.create_drawing()
        time.sleep(0.5)
        self.doc2d = self.kompas.get_doc2d()
        if self.doc2d is None:
            raise RuntimeError("Cannot get drawing interface")
        print("  OK: Drawing created")
        self._style = Style.MAIN

    def line(self, x1, y1, x2, y2, style=None):
        s = style if style is not None else self._style
        self.doc2d.ksLineSeg(x1, y1, x2, y2, s)
        return self

    def circle(self, cx, cy, radius, style=None):
        s = style if style is not None else self._style
        self.doc2d.ksCircle(cx, cy, radius, s)
        return self

    def arc(self, cx, cy, radius, a1, a2, style=None):
        s = style if style is not None else self._style
        self.doc2d.ksArcByAngle(cx, cy, radius, a1, a2, 1, s)
        return self

    def rect(self, x, y, w, h, style=None):
        s = style if style is not None else self._style
        self.line(x, y, x+w, y, s)
        self.line(x+w, y, x+w, y+h, s)
        self.line(x+w, y+h, x, y+h, s)
        self.line(x, y+h, x, y, s)
        return self

    def polygon(self, pts, style=None):
        s = style if style is not None else self._style
        n = len(pts)
        for i in range(n):
            j = (i+1) % n
            self.line(pts[i][0], pts[i][1], pts[j][0], pts[j][1], s)
        return self

    def polyline(self, pts, closed=False, style=None):
        s = style if style is not None else self._style
        n = len(pts)
        for i in range(n - 1):
            self.line(pts[i][0], pts[i][1], pts[i+1][0], pts[i+1][1], s)
        if closed and n > 2:
            self.line(pts[n-1][0], pts[n-1][1], pts[0][0], pts[0][1], s)
        return self

    def regular_polygon(self, cx, cy, radius, n, start_angle=0, style=None):
        pts = []
        for i in range(n):
            ang = math.radians(start_angle + 360*i/n)
            pts.append((cx + radius*math.cos(ang), cy + radius*math.sin(ang)))
        return self.polygon(pts, style)

    def cross_axis(self, cx, cy, sx, sy=None, ext=5):
        if sy is None:
            sy = sx
        self.line(cx-sx/2-ext, cy, cx+sx/2+ext, cy, Style.AXIAL)
        self.line(cx, cy-sy/2-ext, cx, cy+sy/2+ext, Style.AXIAL)
        return self

    def center_mark(self, cx, cy, size=3):
        self.line(cx-size, cy, cx+size, cy, Style.THIN)
        self.line(cx, cy-size, cx, cy+size, Style.THIN)
        return self

    def dashed_line(self, x1, y1, x2, y2):
        return self.line(x1, y1, x2, y2, Style.DASHED)

    def dashed_circle(self, cx, cy, r):
        return self.circle(cx, cy, r, Style.DASHED)

    def dashed_rect(self, x, y, w, h):
        return self.rect(x, y, w, h, Style.DASHED)

    def text(self, x, y, txt, h=5, a=0):
        self.doc2d.ksText(x, y, a, h, 0, 0, txt)
        return self

    def bolt_circle(self, cx, cy, dc, dh, n, sa=0):
        rc = dc/2
        rh = dh/2
        for i in range(n):
            ang = math.radians(sa + 360*i/n)
            hx = cx + rc*math.cos(ang)
            hy = cy + rc*math.sin(ang)
            self.circle(hx, hy, rh)
            self.center_mark(hx, hy)
        return self

    def flange(self, cx, cy, do, di, db, dh, nh):
        self.circle(cx, cy, do/2)
        self.circle(cx, cy, di/2)
        self.cross_axis(cx, cy, do+20)
        self.circle(cx, cy, db/2, Style.AXIAL)
        self.bolt_circle(cx, cy, db, dh, nh)
        return self

    def gear_profile(self, cx, cy, module, teeth):
        d_pitch = module * teeth
        d_outer = d_pitch + 2 * module
        d_root = d_pitch - 2.5 * module
        self.circle(cx, cy, d_outer / 2)
        self.circle(cx, cy, d_root / 2)
        self.circle(cx, cy, d_pitch / 2, Style.AXIAL)
        self.cross_axis(cx, cy, d_outer + 20)
        return self

    def three_view(self, front_func, top_func, side_func, front_w, front_h, top_d, side_w, ox=60, oy=150, gap=20):
        front_func(self, ox, oy)
        top_func(self, ox, oy - gap - top_d)
        side_func(self, ox + front_w + gap, oy)
        return self

    def save(self, fp=None):
        if fp is None:
            fp = os.path.join(self.directory, self.name + ".cdw")
        if not fp.lower().endswith(".cdw"):
            fp = os.path.splitext(fp)[0] + ".cdw"
        self.doc.SaveAs(fp)
        print("OK:", fp)
        return fp

    def zoom_all(self):
        try:
            import pyautogui
            import ctypes
            hwnd = self.kompas.app7.MainWindowHandle
            ctypes.windll.user32.SetForegroundWindow(int(hwnd))
            time.sleep(0.3)
            pyautogui.hotkey('ctrl', '0')
        except Exception:
            pass
        return self

def quick_draw(name="drawing"):
    return Drawing(name)