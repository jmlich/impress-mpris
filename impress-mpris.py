#!/usr/bin/env python3
import uno
import time
import threading
import sys
import subprocess
import os
import traceback
from gi.repository import GLib
from pydbus import SessionBus
from pydbus.generic import signal

# MPRIS XML definition
DBUS_XML = """
<node>
  <interface name="org.mpris.MediaPlayer2">
    <method name="Raise"/>
    <method name="Quit"/>
    <property name="CanQuit" type="b" access="read"/>
    <property name="CanRaise" type="b" access="read"/>
    <property name="HasTrackList" type="b" access="read"/>
    <property name="Identity" type="s" access="read"/>
    <property name="DesktopEntry" type="s" access="read"/>
    <property name="SupportedUriSchemes" type="as" access="read"/>
    <property name="SupportedMimeTypes" type="as" access="read"/>
  </interface>
  <interface name="org.mpris.MediaPlayer2.Player">
    <method name="Next"/>
    <method name="Previous"/>
    <method name="Pause"/>
    <method name="PlayPause"/>
    <method name="Stop"/>
    <method name="Play"/>
    <method name="Seek">
      <arg direction="in" name="Offset" type="x"/>
    </method>
    <method name="SetPosition">
      <arg direction="in" name="TrackId" type="o"/>
      <arg direction="in" name="Position" type="x"/>
    </method>
    <method name="OpenUri">
      <arg direction="in" name="Uri" type="s"/>
    </method>
    <signal name="Seeked">
      <arg name="Position" type="x"/>
    </signal>
    <property name="PlaybackStatus" type="s" access="read"/>
    <property name="LoopStatus" type="s" access="readwrite"/>
    <property name="Rate" type="d" access="readwrite"/>
    <property name="Shuffle" type="b" access="readwrite"/>
    <property name="Metadata" type="a{sv}" access="read"/>
    <property name="Volume" type="d" access="readwrite"/>
    <property name="Position" type="x" access="read"/>
    <property name="MinimumRate" type="d" access="read"/>
    <property name="MaximumRate" type="d" access="read"/>
    <property name="CanGoNext" type="b" access="read"/>
    <property name="CanGoPrevious" type="b" access="read"/>
    <property name="CanPlay" type="b" access="read"/>
    <property name="CanPause" type="b" access="read"/>
    <property name="CanSeek" type="b" access="read"/>
    <property name="CanControl" type="b" access="read"/>
  </interface>
  <interface name="org.freedesktop.DBus.Properties">
    <method name="Get">
      <arg direction="in" name="interface_name" type="s"/>
      <arg direction="in" name="property_name" type="s"/>
      <arg direction="out" name="value" type="v"/>
    </method>
    <method name="GetAll">
      <arg direction="in" name="interface_name" type="s"/>
      <arg direction="out" name="properties" type="a{sv}"/>
    </method>
    <method name="Set">
      <arg direction="in" name="interface_name" type="s"/>
      <arg direction="in" name="property_name" type="s"/>
      <arg direction="in" name="value" type="v"/>
    </method>
    <signal name="PropertiesChanged">
      <arg name="interface_name" type="s"/>
      <arg name="changed_properties" type="a{sv}"/>
      <arg name="invalidated_properties" type="as"/>
    </signal>
  </interface>
</node>
"""

class ImpressMprisBridge:
    dbus = DBUS_XML
    Seeked = signal()
    PropertiesChanged = signal()

    def __init__(self, debug=True, lo_args=[]):
        self.debug = debug
        self.lo_args = lo_args
        self.ctx = None
        self.desktop = None
        self.doc = None
        self.pres = None
        self.controller = None
        
        self._playback_status = "Stopped"
        self._metadata = {}
        self._can_go_next = False
        self._can_go_previous = False
        self._identity = "LibreOffice Impress"
        
        self.connect_to_lo()
        
        # Start polling thread
        self.stop_polling = False
        self.poll_thread = threading.Thread(target=self._poll_lo, daemon=True)
        self.poll_thread.start()

    def log(self, msg):
        if self.debug:
            print(f"LOG: {msg}")

    def start_lo(self):
        try:
            subprocess.check_output(["pgrep", "soffice"])
            self.log("LibreOffice is already running but UNO socket is not responding.")
            return False
        except subprocess.CalledProcessError:
            pass

        self.log(f"LibreOffice not found. Starting LibreOffice Impress detached with args: {self.lo_args}...")
        cmd = ["soffice", "--impress", "--accept=socket,host=localhost,port=2002;urp;StarOffice.ServiceManager"]
        cmd.extend(self.lo_args)
        try:
            subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, 
                            stdin=subprocess.DEVNULL, start_new_session=True, close_fds=True)
            return True
        except Exception as e:
            self.log(f"Failed to start LibreOffice: {e}")
            return False

    def connect_to_lo(self, retry_with_start=True):
        try:
            localCtx = uno.getComponentContext()
            resolver = localCtx.ServiceManager.createInstanceWithContext(
                "com.sun.star.bridge.UnoUrlResolver", localCtx)
            self.ctx = resolver.resolve(
                "uno:socket,host=localhost,port=2002;urp;StarOffice.ServiceManager")
            self.desktop = self.ctx.createInstance("com.sun.star.frame.Desktop")
            self.log("Connected to LibreOffice UNO socket")
            return True
        except Exception as e:
            if retry_with_start:
                if self.start_lo():
                    time.sleep(3)
                    return self.connect_to_lo(retry_with_start=False)
            return False

    def _poll_lo(self):
        while not self.stop_polling:
            try:
                if not self.desktop:
                    self.connect_to_lo(retry_with_start=False)
                    time.sleep(2)
                    continue
                
                self.doc = self.desktop.getCurrentComponent()
                if not self.doc or not hasattr(self.doc, "Presentation"):
                    self._update_state(None, None)
                else:
                    self.pres = self.doc.Presentation
                    try:
                        ctrl = self.pres.getController()
                        if ctrl:
                            self.controller = ctrl
                        else:
                            self.controller = getattr(self.pres, "Controller", None)
                    except:
                        self.controller = getattr(self.pres, "Controller", None)
                    
                    self._update_state(self.pres, self.controller)
            except Exception as e:
                self.log(f"Poll error: {e}")
                self.log(traceback.format_exc())
                # Only disconnect if it's a connection error
                if "socket" in str(e).lower() or "bridge" in str(e).lower():
                    self.desktop = None
            time.sleep(1)

    def _get_metadata_variant(self, meta=None):
        if meta is None: meta = self._metadata
        res = {}
        for k, v in meta.items():
            if k == 'mpris:trackid': res[k] = GLib.Variant('o', v)
            elif isinstance(v, str): res[k] = GLib.Variant('s', v)
            elif isinstance(v, int): res[k] = GLib.Variant('i', v)
            else: res[k] = GLib.Variant('s', str(v))
        return GLib.Variant('a{sv}', res)

    def _update_state(self, pres, controller):
        new_status = "Stopped"
        new_metadata = {}
        new_can_next = False
        new_can_prev = False
        
        if pres:
            if controller:
                try:
                    new_status = "Paused" if controller.isPaused() else "Playing"
                    current = controller.getCurrentSlideIndex()
                    total = controller.getSlideCount()
                    
                    title = str(current + 1)
                    
                    new_metadata = {
                        'mpris:trackid': f'/org/mpris/MediaPlayer2/Track/{current}',
                        'xesam:title': title,
                        'xesam:trackNumber': int(current + 1),
                        'xesam:useCount': int(total)
                    }
                    
                    new_can_next = current < (total - 1)
                    new_can_prev = current > 0
                except Exception as e:
                    self.log(f"Controller state error: {e}")
                    new_status = "Stopped"
            else:
                new_status = "Stopped"
        
        changed = {}
        if new_status != self._playback_status:
            changed["PlaybackStatus"] = GLib.Variant('s', new_status)
        if new_metadata != self._metadata:
            changed["Metadata"] = self._get_metadata_variant(new_metadata)
            
        if new_can_next != self._can_go_next:
            changed["CanGoNext"] = GLib.Variant('b', new_can_next)
        if new_can_prev != self._can_go_previous:
            changed["CanGoPrevious"] = GLib.Variant('b', new_can_prev)
            
        if changed:
            self.log(f"Emitting PropertiesChanged for: {list(changed.keys())}")
            try:
                self.PropertiesChanged("org.mpris.MediaPlayer2.Player", changed, [])
            except Exception as e:
                self.log(f"Signal emission failed: {e}")
            
        self._playback_status = new_status
        self._metadata = new_metadata
        self._can_go_next = new_can_next
        self._can_go_previous = new_can_prev

    # org.freedesktop.DBus.Properties
    def Get(self, interface_name, property_name):
        return self.GetAll(interface_name)[property_name]

    def GetAll(self, interface_name):
        res = {}
        if interface_name == "org.mpris.MediaPlayer2":
            res = {
                "CanQuit": GLib.Variant('b', self.CanQuit),
                "CanRaise": GLib.Variant('b', self.CanRaise),
                "HasTrackList": GLib.Variant('b', self.HasTrackList),
                "Identity": GLib.Variant('s', self.Identity),
                "DesktopEntry": GLib.Variant('s', self.DesktopEntry),
                "SupportedUriSchemes": GLib.Variant('as', self.SupportedUriSchemes),
                "SupportedMimeTypes": GLib.Variant('as', self.SupportedMimeTypes)
            }
        elif interface_name == "org.mpris.MediaPlayer2.Player":
            res = {
                "PlaybackStatus": GLib.Variant('s', self.PlaybackStatus),
                "LoopStatus": GLib.Variant('s', self.LoopStatus),
                "Rate": GLib.Variant('d', self.Rate),
                "Shuffle": GLib.Variant('b', self.Shuffle),
                "Metadata": self._get_metadata_variant(),
                "Volume": GLib.Variant('d', self.Volume),
                "Position": GLib.Variant('x', self.Position),
                "MinimumRate": GLib.Variant('d', self.MinimumRate),
                "MaximumRate": GLib.Variant('d', self.MaximumRate),
                "CanGoNext": GLib.Variant('b', self.CanGoNext),
                "CanGoPrevious": GLib.Variant('b', self.CanGoPrevious),
                "CanPlay": GLib.Variant('b', self.CanPlay),
                "CanPause": GLib.Variant('b', self.CanPause),
                "CanSeek": GLib.Variant('b', self.CanSeek),
                "CanControl": GLib.Variant('b', self.CanControl)
            }
        return res

    def Set(self, interface_name, property_name, value):
        pass

    # org.mpris.MediaPlayer2
    def Raise(self): self.log("Method called: Raise")
    def Quit(self): self.log("Method called: Quit"); sys.exit(0)
    @property
    def CanQuit(self): return True
    @property
    def CanRaise(self): return False
    @property
    def HasTrackList(self): return False
    @property
    def Identity(self): return self._identity
    @property
    def DesktopEntry(self): return "libreoffice-impress"
    @property
    def SupportedUriSchemes(self): return []
    @property
    def SupportedMimeTypes(self): return []

    # org.mpris.MediaPlayer2.Player
    def Next(self):
        self.log("Method called: Next")
        try:
            if self.controller: 
                self.controller.gotoNextSlide()
                self.log("Next slide called")
            else: self.log("No controller for Next")
        except Exception as e: self.log(f"Next failed: {e}")

    def Previous(self):
        self.log("Method called: Previous")
        try:
            if self.controller: 
                self.controller.gotoPreviousSlide()
                self.log("Previous slide called")
            else: self.log("No controller for Previous")
        except Exception as e: self.log(f"Previous failed: {e}")

    def Pause(self):
        self.log("Method called: Pause")
        try:
            if self.controller: 
                self.controller.pause()
                self.log("Pause called")
            else: self.log("No controller for Pause")
        except Exception as e: self.log(f"Pause failed: {e}")

    def Play(self):
        self.log("Method called: Play")
        try:
            if self.controller: 
                self.controller.resume()
                self.log("Resume called")
            elif self.pres: 
                self.pres.start()
                self.log("Presentation start called")
        except Exception as e: self.log(f"Play failed: {e}")

    def PlayPause(self):
        self.log("Method called: PlayPause")
        try:
            if self.controller:
                if self.controller.isPaused(): 
                    self.controller.resume()
                    self.log("Resume called via PlayPause")
                else: 
                    self.controller.pause()
                    self.log("Pause called via PlayPause")
            elif self.pres:
                self.pres.start()
                self.log("Presentation start called via PlayPause")
        except Exception as e: self.log(f"PlayPause failed: {e}")

    def Stop(self):
        self.log("Method called: Stop")
        try:
            if self.pres: 
                self.pres.end()
                self.log("Presentation end called")
        except Exception as e: self.log(f"Stop failed: {e}")

    def Seek(self, Offset): pass
    def SetPosition(self, TrackId, Position): pass
    def OpenUri(self, Uri): pass

    @property
    def PlaybackStatus(self): return self._playback_status
    @property
    def LoopStatus(self): return "None"
    @LoopStatus.setter
    def LoopStatus(self, value): pass
    @property
    def Rate(self): return 1.0
    @Rate.setter
    def Rate(self, value): pass
    @property
    def Shuffle(self): return False
    @Shuffle.setter
    def Shuffle(self, value): pass
    @property
    def Metadata(self): return self._metadata
    @property
    def Volume(self): return 1.0
    @Volume.setter
    def Volume(self, value): pass
    @property
    def Position(self): return 0
    @property
    def MinimumRate(self): return 1.0
    @property
    def MaximumRate(self): return 1.0
    @property
    def CanGoNext(self): return self._can_go_next
    @property
    def CanGoPrevious(self): return self._can_go_previous
    @property
    def CanPlay(self): return True
    @property
    def CanPause(self): return True
    @property
    def CanSeek(self): return False
    @property
    def CanControl(self): return True

if __name__ == "__main__":
    try:
        bus = SessionBus()
        bridge = ImpressMprisBridge(debug=True, lo_args=sys.argv[1:])
        
        bus_name = "org.mpris.MediaPlayer2.impress"
        # Check if name is already taken
        try:
            if bus.dbus.NameHasOwner(bus_name):
                bus_name = f"org.mpris.MediaPlayer2.impress.pid{os.getpid()}"
        except:
            pass # Fallback if NameHasOwner fails
            
        bus.publish(bus_name, ("/org/mpris/MediaPlayer2", bridge))
        print(f"Impress MPRIS Python Bridge started. Bus: {bus_name}")
        loop = GLib.MainLoop()
        loop.run()
    except KeyboardInterrupt:
        sys.exit(0)
    except Exception as e:
        print(f"CRITICAL ERROR: {e}")
        sys.exit(1)
