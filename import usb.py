import time
import win32com.client
from enum import Enum
from win10toast import ToastNotifier
class DeviceType(Enum):
    KEYBOARD = 'Keyboard'; MOUSE = 'Mouse'; HID = 'HID Device (Mouse/Keyboard)'
    STORAGE = 'Flash Storage'; CAMERA = 'Camera'; PRINTER = 'Printer'
    AUDIO = 'Audio Device'; PHONE = 'Phone'; UNKNOWN = 'Unknown Device'
notifier = ToastNotifier()
def guess_type(name):
    n = name.lower()
    if any(k in n for k in ['keyboard', 'kbd']): return DeviceType.KEYBOARD
    if 'mouse' in n: return DeviceType.MOUSE
    if any(k in n for k in ['usb input', 'hid-compliant']): return DeviceType.HID
    if any(k in n for k in ['flash', 'storage', 'mass', 'drive']): return DeviceType.STORAGE
    if any(k in n for k in ['webcam', 'camera']): return DeviceType.CAMERA
    if 'printer' in n: return DeviceType.PRINTER
    if any(k in n for k in ['audio', 'speaker', 'microphone']): return DeviceType.AUDIO
    if 'phone' in n: return DeviceType.PHONE
    return DeviceType.UNKNOWN
def get_devices():
    wmi = win32com.client.Dispatch("WbemScripting.SWbemLocator").ConnectServer(".", "root\\cimv2")
    return {(d.DeviceID, d.Name) for d in wmi.ExecQuery("SELECT * FROM Win32_PnPEntity WHERE PNPDeviceID LIKE 'USB%'") if d.Name}
def monitor():
    print("🟢 USB Monitoring Started - Press Ctrl+C to stop.\n")
    prev = get_devices()
    try:
        while True:
            time.sleep(1.5)
            curr = get_devices()
            for _, name in curr - prev:
                typ = guess_type(name)
                print(f"[+] New Device Connected:\n    ↳ Name: {name}\n    ↳ Type: {typ.value}\n")
                notifier.show_toast("🔌 USB Device Connected", f"{typ.value}\n{name}", duration=5)
            prev = curr
    except KeyboardInterrupt:
        print("\n🛑 Monitoring stopped.")

if __name__ == "__main__":
    monitor()