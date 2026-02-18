# audio_tray_switcher.py
# Windows-only tray tool: switch default audio output between two chosen devices.
#
# Features:
# - Tray icon shows speaker/headphone
# - Toggle output device (double-click or menu item)
# - Settings dialog to choose speaker + headphone device from all render devices
# - Config stored in %APPDATA%\AudioTraySwitcher\config.json
# - Config file is overwritten on OK in settings dialog (as requested)
#
# Install:
#   pip install pystray pillow comtypes
#
# Run:
#   pythonw audio_tray_switcher.py

import json
import os
import sys
import threading
import tempfile
from dataclasses import dataclass
from typing import List, Optional, Tuple

import tkinter as tk
from tkinter import ttk, messagebox

import comtypes
from comtypes import GUID, HRESULT, COMMETHOD, IUnknown
from comtypes.client import CreateObject

from PIL import Image, ImageDraw
import pystray
from pystray import MenuItem as Item


# ---------------- Config ----------------

APP_NAME = "AudioTraySwitcher"
CONFIG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), APP_NAME)
CONFIG_PATH = os.path.join(CONFIG_DIR, "config.json")


def ensure_config_dir():
    os.makedirs(CONFIG_DIR, exist_ok=True)


def atomic_write_json(path: str, data: dict):
    """Write JSON atomically (write temp file then replace)."""
    ensure_config_dir()
    fd, tmp_path = tempfile.mkstemp(prefix="cfg_", suffix=".json", dir=CONFIG_DIR)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, path)
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass


def load_config() -> dict:
    ensure_config_dir()
    if not os.path.exists(CONFIG_PATH):
        cfg = {
            "speaker_device_id": None,
            "headphone_device_id": None,
            "last_active": None,  # "speaker" or "headphone"
        }
        atomic_write_json(CONFIG_PATH, cfg)
        return cfg

    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        cfg = {
            "speaker_device_id": None,
            "headphone_device_id": None,
            "last_active": None,
        }
        atomic_write_json(CONFIG_PATH, cfg)
        return cfg


# ---------------- COM helpers ----------------

def com_init():
    try:
        comtypes.CoInitialize()
    except Exception:
        pass


def com_uninit():
    try:
        comtypes.CoUninitialize()
    except Exception:
        pass


def _unwrap(x):
    """comtypes sometimes returns (value,) or just value."""
    if isinstance(x, tuple) and len(x) == 1:
        return x[0]
    return x


# ---------------- Windows Audio COM (MMDevice + PolicyConfig) ----------------
# Note: Setting default endpoint uses an undocumented interface (PolicyConfig),
# widely used in existing tools, works on Win10/Win11.

# MMDevice
CLSID_MMDeviceEnumerator = GUID("{BCDE0395-E52F-467C-8E3D-C4579291692E}")
IID_IMMDeviceEnumerator = GUID("{A95664D2-9614-4F35-A746-DE8DB63617E6}")

# DataFlow
EDataFlow_eRender = 0

# Roles
ERole_eConsole = 0
ERole_eMultimedia = 1
ERole_eCommunications = 2

# Device state mask
DEVICE_STATE_ACTIVE = 0x00000001

# Property store access
STGM_READ = 0x00000000


class PROPERTYKEY(comtypes.Structure):
    _fields_ = [("fmtid", GUID), ("pid", comtypes.c_ulong)]


# PKEY_Device_FriendlyName
PKEY_Device_FriendlyName = PROPERTYKEY(
    GUID("{A45C254E-DF1C-4EFD-8020-67D146A850E0}"), 14
)


class PROPVARIANT(comtypes.Structure):
    _fields_ = [
        ("vt", comtypes.c_ushort),
        ("wReserved1", comtypes.c_ubyte),
        ("wReserved2", comtypes.c_ubyte),
        ("wReserved3", comtypes.c_ulong),
        ("p", comtypes.c_void_p),
    ]


VT_LPWSTR = 31


class IPropertyStore(IUnknown):
    _iid_ = GUID("{886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99}")
    _methods_ = [
        COMMETHOD([], HRESULT, "GetCount", (["out"], comtypes.POINTER(comtypes.c_ulong), "cProps")),
        COMMETHOD([], HRESULT, "GetAt", (["in"], comtypes.c_ulong, "iProp"), (["out"], comtypes.POINTER(PROPERTYKEY), "pkey")),
        COMMETHOD([], HRESULT, "GetValue", (["in"], comtypes.POINTER(PROPERTYKEY), "key"),
                  (["out"], comtypes.POINTER(PROPVARIANT), "pv")),
        COMMETHOD([], HRESULT, "SetValue"),
        COMMETHOD([], HRESULT, "Commit"),
    ]


class IMMDevice(IUnknown):
    _iid_ = GUID("{D666063F-1587-4E43-81F1-B948E807363F}")
    _methods_ = [
        # Activate is not needed here, but signature included for correctness
        COMMETHOD([], HRESULT, "Activate",
                  (["in"], GUID, "iid"),
                  (["in"], comtypes.c_ulong, "dwClsCtx"),
                  (["in"], comtypes.c_void_p, "pActivationParams"),
                  (["out"], comtypes.POINTER(comtypes.c_void_p), "ppInterface")),
        COMMETHOD([], HRESULT, "OpenPropertyStore",
                  (["in"], comtypes.c_ulong, "stgmAccess"),
                  (["out"], comtypes.POINTER(comtypes.POINTER(IPropertyStore)), "ppProperties")),
        COMMETHOD([], HRESULT, "GetId",
                  (["out"], comtypes.POINTER(comtypes.c_wchar_p), "ppstrId")),
        COMMETHOD([], HRESULT, "GetState",
                  (["out"], comtypes.POINTER(comtypes.c_ulong), "pdwState")),
    ]


class IMMDeviceCollection(IUnknown):
    _iid_ = GUID("{0BD7A1BE-7A1A-44DB-8397-C0A11A2E5A66}")
    _methods_ = [
        COMMETHOD([], HRESULT, "GetCount", (["out"], comtypes.POINTER(comtypes.c_uint), "pcDevices")),
        COMMETHOD([], HRESULT, "Item", (["in"], comtypes.c_uint, "nDevice"),
                  (["out"], comtypes.POINTER(comtypes.POINTER(IMMDevice)), "ppDevice")),
    ]


class IMMDeviceEnumerator(IUnknown):
    _iid_ = IID_IMMDeviceEnumerator
    _methods_ = [
        COMMETHOD([], HRESULT, "EnumAudioEndpoints",
                  (["in"], comtypes.c_int, "dataFlow"),
                  (["in"], comtypes.c_uint, "dwStateMask"),
                  (["out"], comtypes.POINTER(comtypes.POINTER(IMMDeviceCollection)), "ppDevices")),
        COMMETHOD([], HRESULT, "GetDefaultAudioEndpoint",
                  (["in"], comtypes.c_int, "dataFlow"),
                  (["in"], comtypes.c_int, "role"),
                  (["out"], comtypes.POINTER(comtypes.POINTER(IMMDevice)), "ppEndpoint")),
        COMMETHOD([], HRESULT, "GetDevice",
                  (["in"], comtypes.c_wchar_p, "pwstrId"),
                  (["out"], comtypes.POINTER(comtypes.POINTER(IMMDevice)), "ppDevice")),
        COMMETHOD([], HRESULT, "RegisterEndpointNotificationCallback"),
        COMMETHOD([], HRESULT, "UnregisterEndpointNotificationCallback"),
    ]


# PolicyConfig (undocumented)
class IPolicyConfig(IUnknown):
    _iid_ = GUID("{F8679F50-850A-41CF-9C72-430F290290C8}")
    _methods_ = [
        COMMETHOD([], HRESULT, "GetMixFormat"),
        COMMETHOD([], HRESULT, "GetDeviceFormat"),
        COMMETHOD([], HRESULT, "ResetDeviceFormat"),
        COMMETHOD([], HRESULT, "SetDeviceFormat"),
        COMMETHOD([], HRESULT, "GetProcessingPeriod"),
        COMMETHOD([], HRESULT, "SetProcessingPeriod"),
        COMMETHOD([], HRESULT, "GetShareMode"),
        COMMETHOD([], HRESULT, "SetShareMode"),
        COMMETHOD([], HRESULT, "GetPropertyValue"),
        COMMETHOD([], HRESULT, "SetPropertyValue"),
        COMMETHOD([], HRESULT, "SetDefaultEndpoint",
                  (["in"], comtypes.c_wchar_p, "wszDeviceId"),
                  (["in"], comtypes.c_int, "role")),
        COMMETHOD([], HRESULT, "SetEndpointVisibility"),
    ]


CLSID_PolicyConfigClient = GUID("{870AF99C-171D-4F9E-AF0D-E63DF40C2BC9}")


def get_enumerator() -> IMMDeviceEnumerator:
    com_init()
    return CreateObject(CLSID_MMDeviceEnumerator, interface=IMMDeviceEnumerator)


def _co_get_default_audio_endpoint(enum: IMMDeviceEnumerator) -> Optional[IMMDevice]:
    """
    comtypes OUT param handling:
    Depending on version, either:
      - returns device directly
      - or returns (device,)
    """
    try:
        dev = enum.GetDefaultAudioEndpoint(EDataFlow_eRender, ERole_eMultimedia)
        dev = _unwrap(dev)
        return dev
    except TypeError:
        # Fallback: older calling style (rare)
        dev_ptr = comtypes.POINTER(IMMDevice)()
        hr = enum.GetDefaultAudioEndpoint(EDataFlow_eRender, ERole_eMultimedia, comtypes.byref(dev_ptr))
        if hr == 0 and dev_ptr:
            return dev_ptr
        return None


def _co_enum_audio_endpoints(enum: IMMDeviceEnumerator) -> Optional[IMMDeviceCollection]:
    try:
        coll = enum.EnumAudioEndpoints(EDataFlow_eRender, DEVICE_STATE_ACTIVE)
        coll = _unwrap(coll)
        return coll
    except TypeError:
        coll_ptr = comtypes.POINTER(IMMDeviceCollection)()
        hr = enum.EnumAudioEndpoints(EDataFlow_eRender, DEVICE_STATE_ACTIVE, comtypes.byref(coll_ptr))
        if hr == 0 and coll_ptr:
            return coll_ptr
        return None


def _co_get_id(dev: IMMDevice) -> Optional[str]:
    try:
        did = dev.GetId()
        did = _unwrap(did)
        if isinstance(did, comtypes.c_wchar_p):
            did = did.value
        return str(did) if did else None
    except TypeError:
        did_ptr = comtypes.c_wchar_p()
        hr = dev.GetId(comtypes.byref(did_ptr))
        if hr == 0 and did_ptr.value:
            return did_ptr.value
        return None


def _co_open_property_store(dev: IMMDevice) -> Optional[IPropertyStore]:
    try:
        store = dev.OpenPropertyStore(STGM_READ)
        store = _unwrap(store)
        return store
    except TypeError:
        store_ptr = comtypes.POINTER(IPropertyStore)()
        hr = dev.OpenPropertyStore(STGM_READ, comtypes.byref(store_ptr))
        if hr == 0 and store_ptr:
            return store_ptr
        return None


def _co_store_get_value(store: IPropertyStore, key: PROPERTYKEY) -> Optional[PROPVARIANT]:
    try:
        pv = store.GetValue(comtypes.byref(key))
        pv = _unwrap(pv)
        return pv if isinstance(pv, PROPVARIANT) else None
    except TypeError:
        pv = PROPVARIANT()
        hr = store.GetValue(comtypes.byref(key), comtypes.byref(pv))
        if hr == 0:
            return pv
        return None


def propvariant_to_str(pv: PROPVARIANT) -> str:
    pv = _unwrap(pv)
    if not isinstance(pv, PROPVARIANT):
        return ""
    if pv.vt != VT_LPWSTR or not pv.p:
        return ""
    return comtypes.wstring_at(pv.p)


def get_device_friendly_name(dev: IMMDevice) -> str:
    store = _co_open_property_store(dev)
    if not store:
        return ""
    pv = _co_store_get_value(store, PKEY_Device_FriendlyName)
    if not pv:
        return ""
    return propvariant_to_str(pv) or ""


def list_render_devices() -> List[Tuple[str, str]]:
    """
    Returns list of (device_id, friendly_name) for active render devices.
    """
    enum = get_enumerator()
    coll = _co_enum_audio_endpoints(enum)
    if not coll:
        return []

    try:
        count = coll.GetCount()
        count = _unwrap(count)
        if isinstance(count, comtypes.c_uint):
            count = count.value
        count = int(count)
    except TypeError:
        c = comtypes.c_uint(0)
        hr = coll.GetCount(comtypes.byref(c))
        count = c.value if hr == 0 else 0
    except Exception:
        count = 0

    out: List[Tuple[str, str]] = []
    for i in range(count):
        try:
            dev = coll.Item(i)
            dev = _unwrap(dev)
        except TypeError:
            dev_ptr = comtypes.POINTER(IMMDevice)()
            hr = coll.Item(i, comtypes.byref(dev_ptr))
            dev = dev_ptr if hr == 0 else None

        if not dev:
            continue

        dev_id = _co_get_id(dev)
        if not dev_id:
            continue
        name = get_device_friendly_name(dev) or dev_id
        out.append((dev_id, name))

    out.sort(key=lambda x: x[1].lower())
    return out


def get_default_render_device_id() -> Optional[str]:
    enum = get_enumerator()
    dev = _co_get_default_audio_endpoint(enum)
    if not dev:
        return None
    return _co_get_id(dev)


def set_default_render_device(device_id: str) -> bool:
    """
    Sets default output device for Console/Multimedia/Communications roles.
    """
    com_init()
    try:
        policy = CreateObject(CLSID_PolicyConfigClient, interface=IPolicyConfig)
        for role in (ERole_eConsole, ERole_eMultimedia, ERole_eCommunications):
            hr = policy.SetDefaultEndpoint(device_id, role)
            if hr != 0:
                return False
        return True
    except Exception:
        return False


# ---------------- Icons ----------------

def make_speaker_icon(size=64) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    black = (30, 30, 30, 255)
    white = (255, 255, 255, 255)

    # Outline thickness (skalieren mit Icongröße)
    o = max(2, int(size * 0.06))

    # Geometrie
    box = [size * 0.18, size * 0.28, size * 0.38, size * 0.72]
    cone = [(size * 0.38, size * 0.36), (size * 0.55, size * 0.26), (size * 0.55, size * 0.74), (size * 0.38, size * 0.64)]

    arc1 = [size * 0.50, size * 0.30, size * 0.78, size * 0.70]
    arc2 = [size * 0.56, size * 0.22, size * 0.90, size * 0.78]
    arc_w = max(2, int(size * 0.06))

    # --- Weißer Rand: erst "dicker" zeichnen ---
    # Box
    d.rectangle([box[0] - o, box[1] - o, box[2] + o, box[3] + o], fill=white)
    # Cone (leicht nach außen versetzt)
    cone_outline = [(x + (-o if x < size * 0.47 else o), y + (-o if y < size * 0.50 else o)) for x, y in cone]
    d.polygon(cone_outline, fill=white)
    # Waves: weiß mit größerer Linienbreite
    d.arc(arc1, start=300, end=60, fill=white, width=arc_w + o)
    d.arc(arc2, start=300, end=60, fill=white, width=arc_w + o)

    # --- Schwarze Form oben drauf ---
    d.rectangle(box, fill=black)
    d.polygon(cone, fill=black)
    d.arc(arc1, start=300, end=60, fill=black, width=arc_w)
    d.arc(arc2, start=300, end=60, fill=black, width=arc_w)

    return img


def make_headphone_icon(size=64) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    black = (30, 30, 30, 255)
    white = (255, 255, 255, 255)

    o = max(2, int(size * 0.06))
    band_w = max(2, int(size * 0.08))

    # Geometrie
    band_bbox = [size * 0.18, size * 0.10, size * 0.82, size * 0.82]

    left_cup = [size * 0.16, size * 0.42, size * 0.30, size * 0.72]
    right_cup = [size * 0.70, size * 0.42, size * 0.84, size * 0.72]
    r = int(size * 0.06)

    # --- Weißer Rand ---
    # Headband (breiter)
    d.arc(band_bbox, start=200, end=-20, fill=white, width=band_w + o)

    # Earcups: als weißer "größerer" RoundedRect
    d.rounded_rectangle(
        [left_cup[0] - o, left_cup[1] - o, left_cup[2] + o, left_cup[3] + o],
        radius=r + o,
        fill=white
    )
    d.rounded_rectangle(
        [right_cup[0] - o, right_cup[1] - o, right_cup[2] + o, right_cup[3] + o],
        radius=r + o,
        fill=white
    )

    # --- Schwarze Form oben drauf ---
    d.arc(band_bbox, start=200, end=-20, fill=black, width=band_w)
    d.rounded_rectangle(left_cup, radius=r, fill=black)
    d.rounded_rectangle(right_cup, radius=r, fill=black)

    return img



# ---------------- App ----------------

@dataclass
class DeviceChoice:
    device_id: str
    name: str


class AudioTraySwitcherApp:
    def __init__(self):
        self.cfg = load_config()

        # Tk must be created on main thread
        self.root = tk.Tk()
        self.root.withdraw()

        self.icon_speaker = make_speaker_icon()
        self.icon_headphone = make_headphone_icon()

        self.icon = pystray.Icon(
            APP_NAME,
            icon=self.icon_speaker,
            title=APP_NAME,
            menu=pystray.Menu(
                Item("Umschalten", self.on_toggle, default=True),  # default action: typically double-click
                Item("Settings…", self.on_settings),
                Item("Config öffnen", self.on_open_config),
                Item("Beenden", self.on_exit),
            ),
        )

        self.refresh_icon_from_system()

    def refresh_icon_from_system(self):
        try:
            default_id = get_default_render_device_id()
        except Exception:
            default_id = None

        spk = self.cfg.get("speaker_device_id")
        hp = self.cfg.get("headphone_device_id")

        if default_id and spk and default_id == spk:
            self.icon.icon = self.icon_speaker
            self.cfg["last_active"] = "speaker"
        elif default_id and hp and default_id == hp:
            self.icon.icon = self.icon_headphone
            self.cfg["last_active"] = "headphone"
        else:
            last = self.cfg.get("last_active")
            self.icon.icon = self.icon_headphone if last == "headphone" else self.icon_speaker

    def run(self):
        # Run tray icon in a background thread; keep Tk mainloop in main thread.
        t = threading.Thread(target=self.icon.run, daemon=True)
        t.start()
        self.root.mainloop()

    def on_exit(self, icon=None, item=None):
        try:
            self.icon.stop()
        except Exception:
            pass
        self.root.after(0, self.root.destroy)

    def on_open_config(self, icon=None, item=None):
        try:
            os.startfile(CONFIG_PATH)
        except Exception:
            self.root.after(0, lambda: messagebox.showerror(APP_NAME, f"Kann Config nicht öffnen:\n{CONFIG_PATH}"))

    def on_settings(self, icon=None, item=None):
        self.root.after(0, self.show_settings_dialog)

    def on_toggle(self, icon=None, item=None):
        com_init()
        try:
            spk = self.cfg.get("speaker_device_id")
            hp = self.cfg.get("headphone_device_id")
            if not spk or not hp:
                self.root.after(0, lambda: messagebox.showwarning(
                    APP_NAME,
                    "Bitte zuerst in Settings einen Lautsprecher und einen Kopfhörer auswählen."
                ))
                return

            try:
                default_id = get_default_render_device_id()
            except Exception:
                default_id = None

            # Decide target
            if default_id == spk:
                target = hp
                self.cfg["last_active"] = "headphone"
            elif default_id == hp:
                target = spk
                self.cfg["last_active"] = "speaker"
            else:
                # If system default is neither, fall back to last_active or speaker
                target = hp if self.cfg.get("last_active") == "speaker" else spk
                self.cfg["last_active"] = "headphone" if target == hp else "speaker"

            ok = set_default_render_device(target)
            if not ok:
                self.root.after(0, lambda: messagebox.showerror(
                    APP_NAME,
                    "Umschalten fehlgeschlagen.\n"
                    "Prüfe, ob das Zielgerät aktiv ist. Ggf. Tool als Admin starten."
                ))
                return

            # update icon
            self.icon.icon = self.icon_speaker if target == spk else self.icon_headphone

        finally:
            com_uninit()

    def show_settings_dialog(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Settings – AudioTraySwitcher")
        dlg.resizable(False, False)
        dlg.grab_set()

        try:
            devices = [DeviceChoice(did, name) for did, name in list_render_devices()]
        except Exception:
            devices = []

        if not devices:
            ttk.Label(dlg, text="Keine Ausgabegeräte gefunden.").grid(row=0, column=0, padx=12, pady=12)
            ttk.Button(dlg, text="OK", command=dlg.destroy).grid(row=1, column=0, padx=12, pady=(0, 12))
            return

        name_by_id = {d.device_id: d.name for d in devices}
        names = [d.name for d in devices]

        spk_id = self.cfg.get("speaker_device_id")
        hp_id = self.cfg.get("headphone_device_id")

        spk_var = tk.StringVar(value=name_by_id.get(spk_id, names[0]))
        hp_var = tk.StringVar(value=name_by_id.get(hp_id, names[0]))

        frm = ttk.Frame(dlg, padding=12)
        frm.grid(row=0, column=0)

        ttk.Label(frm, text="Lautsprecher (Icon: Speaker):").grid(row=0, column=0, sticky="w", pady=(0, 6))
        spk_box = ttk.Combobox(frm, textvariable=spk_var, values=names, state="readonly", width=60)
        spk_box.grid(row=1, column=0, sticky="we", pady=(0, 12))

        ttk.Label(frm, text="Kopfhörer (Icon: Headphones):").grid(row=2, column=0, sticky="w", pady=(0, 6))
        hp_box = ttk.Combobox(frm, textvariable=hp_var, values=names, state="readonly", width=60)
        hp_box.grid(row=3, column=0, sticky="we", pady=(0, 12))

        btns = ttk.Frame(frm)
        btns.grid(row=4, column=0, sticky="e")

        def on_ok():
            spk_name = spk_var.get()
            hp_name = hp_var.get()

            # Map selected names back to ids
            # (Names can theoretically collide; first match wins.)
            def first_id_for_name(n: str) -> Optional[str]:
                for d in devices:
                    if d.name == n:
                        return d.device_id
                return None

            new_spk = first_id_for_name(spk_name)
            new_hp = first_id_for_name(hp_name)

            if not new_spk or not new_hp:
                messagebox.showerror(APP_NAME, "Ungültige Auswahl.")
                return

            self.cfg["speaker_device_id"] = new_spk
            self.cfg["headphone_device_id"] = new_hp

            # overwrite config file on OK (as requested)
            atomic_write_json(CONFIG_PATH, self.cfg)

            # update tray icon to reflect system state
            self.refresh_icon_from_system()

            dlg.destroy()

        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(btns, text="OK", command=on_ok).grid(row=0, column=1)

        # Center dialog-ish
        dlg.update_idletasks()
        w = dlg.winfo_width()
        h = dlg.winfo_height()
        x = (dlg.winfo_screenwidth() // 2) - (w // 2)
        y = (dlg.winfo_screenheight() // 2) - (h // 2)
        dlg.geometry(f"{w}x{h}+{x}+{y}")


def main():
    if sys.platform != "win32":
        print("Dieses Tool ist Windows-only.")
        sys.exit(1)

    app = AudioTraySwitcherApp()
    app.run()


if __name__ == "__main__":
    main()
