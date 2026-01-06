import time
import os
import pyautogui
import win32gui
import win32com.client
import pythoncom
import ctypes

# =========================
# CONFIG
# =========================
IMAGE_DIR = r"D:\Kalaivanan\Induction Training\screenshot"
FULLSCREEN_THRESHOLD = 0.92   # 92% of screen
CAPTURE_KEY_DELAY = 0.3       # seconds

os.makedirs(IMAGE_DIR, exist_ok=True)

# =========================
# KEY STATE CHECK (ALT + Q)
# =========================
def is_alt_q_pressed():
    ALT = 0x12
    Q = 0x51
    return (
        ctypes.windll.user32.GetAsyncKeyState(ALT) & 0x8000 and
        ctypes.windll.user32.GetAsyncKeyState(Q) & 0x8000
    )

# =========================
# ACTIVE WINDOW DETECTION
# =========================
def get_active_window_rect():
    hwnd = win32gui.GetForegroundWindow()
    if not hwnd:
        return None

    left, top, right, bottom = win32gui.GetWindowRect(hwnd)
    return left, top, right - left, bottom - top

def is_fullscreen(rect):
    screen_w, screen_h = pyautogui.size()
    _, _, w, h = rect
    return (
        w >= screen_w * FULLSCREEN_THRESHOLD and
        h >= screen_h * FULLSCREEN_THRESHOLD
    )

# =========================
# SCREENSHOT
# =========================
def capture_active_window():
    rect = get_active_window_rect()
    if not rect:
        raise RuntimeError("No active window detected")

    if not is_fullscreen(rect):
        raise RuntimeError("Active window is not full screen")

    x, y, w, h = rect
    img = pyautogui.screenshot(region=(x, y, w, h))

    path = os.path.join(
        IMAGE_DIR, f"capture_{int(time.time())}.png"
    )
    img.save(path)
    return path

# =========================
# POWERPOINT
# =========================
def get_or_create_slide(pres):
    for slide in pres.Slides:
        if slide.Shapes.Count == 0:
            return slide
    return pres.Slides.Add(pres.Slides.Count + 1, 12)

def paste_to_powerpoint(image_path):
    ppt = win32com.client.GetObject(Class="PowerPoint.Application")
    pres = ppt.ActivePresentation

    slide = get_or_create_slide(pres)
    ppt.ActiveWindow.View.GotoSlide(slide.SlideIndex)

    shp = slide.Shapes.AddPicture(
        FileName=image_path,
        LinkToFile=False,
        SaveWithDocument=True,
        Left=20,
        Top=20
    )

    shp.LockAspectRatio = True
    if shp.Width > 900:
        shp.Width = 900

# =========================
# MAIN LOOP
# =========================
def run():
    print("Automation running")
    print("Play video in FULL SCREEN")
    print("Press ALT + Q to capture")
    print("Press CTRL + C to exit")

    last_capture = 0

    while True:
        if is_alt_q_pressed():
            now = time.time()
            if now - last_capture > CAPTURE_KEY_DELAY:
                pythoncom.CoInitialize()
                try:
                    img = capture_active_window()
                    paste_to_powerpoint(img)
                    print("Captured and pasted to PowerPoint")
                except Exception as e:
                    print(f"ERROR: {e}")
                finally:
                    pythoncom.CoUninitialize()
                last_capture = now

        time.sleep(0.05)

# =========================
# ENTRY POINT
# =========================
if __name__ == "__main__":
    run()
