import os
import struct
import ctypes
from time import perf_counter
from enum import Enum
from dataclasses import dataclass
from ctypes import c_byte, byref, sizeof, c_ulong, resize, wstring_at, c_void_p, c_ubyte, create_string_buffer, WinError
from ctypes.wintypes import DWORD, HANDLE, LPVOID, BOOL
from typing import Optional
from pathlib import Path
from .winusb import WinUSBApi
from .winusbclasses import GUID, DIGCF_ALLCLASSES, DIGCF_DEFAULT, DIGCF_PRESENT, DIGCF_PROFILE, DIGCF_DEVICE_INTERFACE, \
    SpDeviceInterfaceData,  SpDeviceInterfaceDetailData, SpDevinfoData, GENERIC_WRITE, GENERIC_READ, FILE_SHARE_WRITE, \
    FILE_SHARE_READ, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, FILE_FLAG_OVERLAPPED, INVALID_HANDLE_VALUE, \
    UsbInterfaceDescriptor, PipeInfo, ERROR_IO_INCOMPLETE, ERROR_IO_PENDING, Overlapped
from .winusbutils import SetupDiGetClassDevs, SetupDiEnumDeviceInterfaces, SetupDiGetDeviceInterfaceDetail, is_device, \
    CreateFile, WinUsb_Initialize, Close_Handle, WinUsb_Free, GetLastError, WinUsb_QueryDeviceInformation, \
    WinUsb_GetAssociatedInterface, WinUsb_QueryInterfaceSettings, WinUsb_QueryPipe, WinUsb_ControlTransfer, \
    WinUsb_WritePipe, WinUsb_ReadPipe, WinUsb_GetOverlappedResult, SetupDiGetDeviceRegistryProperty, \
    WinUsb_SetPipePolicy, WinUsb_FlushPipe, SPDRP_FRIENDLYNAME
from .logger import Logger, logging

def is_64bit():
    return struct.calcsize('P') * 8 == 64

_kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
CancelIoEx = _kernel32.CancelIoEx
CancelIoEx.argtypes = (HANDLE, LPVOID)
CancelIoEx.restype  = BOOL


def _profile_enabled_from_env() -> bool:
    """Return True when profiling is enabled via the env var WINUSB_PROFILE."""
    raw = os.environ.get("WINUSB_PROFILE")
    if raw is None:
        return False
    return raw not in ("0", "false", "False", "")


class _NullTimer:
    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        return False


class _ProfileTimer:
    def __init__(self, profiler: "_Profiler", label: str, extra: Optional[str] = None) -> None:
        self.profiler = profiler
        self.label = label
        self.extra = extra
        self.start = None

    def __enter__(self):
        self.start = perf_counter()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.start is None:
            return False
        elapsed_ms = (perf_counter() - self.start) * 1000
        self.profiler.log(self.label, elapsed_ms, self.extra)
        return False


class _Profiler:
    def __init__(self, enabled: bool, logger):
        self.enabled = enabled
        self.logger = logger

    def time(self, label: str, extra: Optional[str] = None):
        if not self.enabled:
            return _NullTimer()
        return _ProfileTimer(self, label, extra)

    def log(self, label: str, duration_ms: float, extra: Optional[str] = None):
        if not self.enabled:
            return
        msg = f"[PROFILE] {label} took {duration_ms:.2f}ms"
        if extra:
            msg += f" | {extra}"
        self.logger.debug(msg)

@dataclass
class UsbDevice:
    name:str
    path:str
    api:WinUSBApi
    handle_file:HANDLE = INVALID_HANDLE_VALUE
    handle_winusb:c_void_p = c_void_p()
    interface_index:int = -1
    logging_level:int = logging.INFO
    logging_filepath:Optional[Path] = None
    profiler: Optional[_Profiler] = None

    def __post_init__(self):
        self.logger = Logger(self.name, level=self.logging_level, log_file=self.logging_filepath).get_logger()
        self.logger.debug(f"UsbDevice initialized: {self}")
        if not self.profiler:
            self.profiler = _Profiler(False, self.logger)

    def _profile_time(self, label: str, extra: Optional[str] = None):
        return self.profiler.time(label, extra)

    def init_device(self) -> bool:
        self.logger.debug(f"Initializing {self.name} with: {self.path}")

        with self._profile_time("UsbDevice.init_device"):
            # Reset internal handles first to avoid stale state
            self.handle_winusb = c_void_p()
            self.handle_file = INVALID_HANDLE_VALUE

            self.logger.debug(f"[DEBUG] Opening handle for {self.path}, handle={self.handle_winusb}")

            # Open the device (should be a WinUSB *interface* path if promotion succeeded)
            with self._profile_time("UsbDevice.CreateFileW"):
                self.handle_file = self.api.exec_function_kernel32(
                    CreateFile,
                    self.path,
                    GENERIC_WRITE | GENERIC_READ,
                    FILE_SHARE_WRITE | FILE_SHARE_READ,
                    None,
                    OPEN_EXISTING,
                    FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OVERLAPPED,
                    None
                )

            if self.handle_file == INVALID_HANDLE_VALUE:
                err = self.get_last_error_code()
                self.logger.error(f"CreateFile failed for {self.path}: {err}")
                return False

            self.logger.debug(f"Device opened successfully at {self.path}")

            # Initialize WinUSB handle
            with self._profile_time("UsbDevice.WinUsb_Initialize"):
                result = self.api.exec_function_winusb(WinUsb_Initialize, self.handle_file, byref(self.handle_winusb))

            if result == 0:
                err = self.get_last_error_code()
                self.logger.error(f"WinUsb_Initialize failed for {self.path}: {err}")
                # Clean up to avoid leaking/keeping stale handles
                try:
                    self.api.exec_function_kernel32(Close_Handle, self.handle_file)
                except Exception:
                    pass
                self.handle_file = INVALID_HANDLE_VALUE
                self.handle_winusb = c_void_p()
                raise ctypes.WinError(err)

            self.logger.debug("WinUSB handle initialized successfully.")
            return True
    
    def get_last_error_code(self):
        return self.api.exec_function_kernel32(GetLastError)

    def close_device(self) -> bool:
        """Abort pending overlapped I/O and free the WinUSB handle."""
        # abort any pending overlapped I/O
        try:
            CancelIoEx(self.handle_file, None)
        except Exception:
            pass

        # free native handles
        result_file = self.api.exec_function_kernel32(Close_Handle, self.handle_file)
        result_winusb = self.api.exec_function_winusb(WinUsb_Free, self.handle_winusb)

        # clear internal state
        self.handle_file = INVALID_HANDLE_VALUE
        self.handle_winusb = c_void_p()

        return bool(result_file != 0 and result_winusb != 0)

    def query_device_info(self, query=1):
        info_type = c_ulong(query)
        buff = (c_void_p * 1)()
        buff_length = c_ulong(sizeof(c_void_p))
        result = self.api.exec_function_winusb(WinUsb_QueryDeviceInformation, self.handle_winusb, info_type,
                                        byref(buff_length), buff)
        if result != 0:
            return buff[0]
        else:
            return -1

    def query_interface_settings(self, index):
        if self.interface_index != -1:
            temp_handle_winusb = self.handle_winusb
            if self.interface_index != 0:
                result = self.api.exec_function_winusb(WinUsb_GetAssociatedInterface, self.handle_winusb,
                                                    c_ubyte(index), byref(temp_handle_winusb))
                if result == 0:
                    return False
            interface_descriptor = UsbInterfaceDescriptor()
            result = self.api.exec_function_winusb(WinUsb_QueryInterfaceSettings, temp_handle_winusb, c_ubyte(0),
                                                byref(interface_descriptor))
            if result != 0:
                return interface_descriptor
            else:
                return None
        else:
            return None

    def change_interface(self, index):
        result = self.api.exec_function_winusb(WinUsb_GetAssociatedInterface, self.handle_winusb, c_ubyte(index),
                                            byref(self.handle_winusb))
        if result != 0:
            self.interface_index = index
            return True
        else:
            return False

    def query_pipe(self, pipe_index):
        pipe_info = PipeInfo()
        result = self.api.exec_function_winusb(WinUsb_QueryPipe, self.handle_winusb, c_ubyte(0), pipe_index,
                                            byref(pipe_info))
        if result != 0:
            return pipe_info
        else:
            return None

    def control_transfer(self, setup_packet:bytes, buff=None):
        if buff != None:
            if setup_packet.length > 0:  # Host 2 Device
                buff = (c_ubyte * setup_packet.length)(*buff)
                buffer_length = setup_packet.length
            else:  # Device 2 Host
                buff = (c_ubyte * setup_packet.length)()
                buffer_length = setup_packet.length
        else:
            buff = c_ubyte()
            buffer_length = 0

        result = self.api.exec_function_winusb(WinUsb_ControlTransfer, self.handle_winusb, setup_packet, byref(buff),
                                            c_ulong(buffer_length), byref(c_ulong(0)), None)
        return {"result": result != 0, "buffer": [buff]}

    def write(self, pipe_id:int, write_buffer:bytearray):
        buffer_type = c_ubyte * len(write_buffer)
        write_buffer = buffer_type(*write_buffer)
        written = c_ulong(0)

        if not self.handle_winusb:
            raise ValueError("WinUSB handle is not initialized")

        result = self.api.exec_function_winusb(
            WinUsb_WritePipe, self.handle_winusb, c_ubyte(pipe_id), 
            write_buffer, c_ulong(len(write_buffer)), byref(written), None
        )

        if result == 0:
            raise ctypes.WinError(self.get_last_error_code())

        return written.value

    def read(self, pipe_id: int, length_buffer: int) -> bytearray:
        read_buffer = (c_ubyte * length_buffer)()
        read = c_ulong(0)

        # Call WinUsb_ReadPipe
        result = self.api.exec_function_winusb(
            WinUsb_ReadPipe, self.handle_winusb, c_ubyte(pipe_id),
            read_buffer, c_ulong(length_buffer), byref(read), None
        )
        
        if result != 0:
            if read.value != length_buffer:
                return bytearray(read_buffer[:read.value])  # Return only the valid bytes
            else:
                return bytearray(read_buffer)  # Return the entire buffer
        else:
            error_code = self.get_last_error_code()
            if error_code != 0:
                raise ctypes.WinError(error_code)
            else:
                raise RuntimeError("WinUsb_ReadPipe failed but no error code was returned.")

    def set_timeout(self, pipe_id:int, timeout_ms:int) -> int:
        class POLICY_TYPE:
            SHORT_PACKET_TERMINATE = 1
            AUTO_CLEAR_STALL = 2
            PIPE_TRANSFER_TIMEOUT = 3
            IGNORE_SHORT_PACKETS = 4
            ALLOW_PARTIAL_READS = 5
            AUTO_FLUSH = 6
            RAW_IO = 7

        policy_type = c_ulong(POLICY_TYPE.PIPE_TRANSFER_TIMEOUT)
        value_length = c_ulong(4)
        value = c_ulong(timeout_ms)
        result = self.api.exec_function_winusb(WinUsb_SetPipePolicy, self.handle_winusb, c_ubyte(pipe_id),
                                            policy_type, value_length, byref(value))
        return result

    def flush(self, pipe_id:int):
        result = self.api.exec_function_winusb(WinUsb_FlushPipe, self.handle_winusb, c_ubyte(pipe_id))
        return result

    def _overlapped_read_do(self, pipe_id:int) -> bool:
        self.olread_ol.Internal = 0
        self.olread_ol.InternalHigh = 0
        self.olread_ol.Offset = 0
        self.olread_ol.OffsetHigh = 0
        self.olread_ol.Pointer = 0
        self.olread_ol.hEvent = 0                
        result = self.api.exec_function_winusb(WinUsb_ReadPipe, self.handle_winusb, c_ubyte(pipe_id), self.olread_buf, 
                                            c_ulong(self.olread_buflen), byref(c_ulong(0)), byref(self.olread_ol))
        if result != 0:
            return True
        else:
            return False
                
    def overlapped_read_init(self, pipe_id, length_buffer) -> bool:
        self.olread_ol = Overlapped()
        self.olread_buf = create_string_buffer(length_buffer)
        self.olread_buflen = length_buffer
        return self._overlapped_read_do(pipe_id)

    def overlapped_read(self, pipe_id:int) -> str:
        """ keep on reading overlapped, return bytearray, empty if nothing to read, None if err"""
        rl = c_ulong(0)
        result = self.api.exec_function_winusb(WinUsb_GetOverlappedResult, self.handle_winusb, byref(self.olread_ol),byref(rl),True)
        if result == 0:
            last_error = self.get_last_error_code()
            if last_error == ERROR_IO_PENDING or \
                last_error == ERROR_IO_INCOMPLETE:
                return str(last_error)
            else:
                return None
        else:
            ret = self.olread_buf[0:rl.value]
            # self._overlapped_read_do(pipe_id)
            return ret

def is_64bit():
    return struct.calcsize('P') * 8 == 64

byte_array = c_byte * 8
class WinUsbPy(object):
    class GUIDEnum(Enum):
        USB_DEVICE = GUID(0xA5DCBF10, 0x6530, 0x11D2, byte_array(0x90, 0x1F, 0x00, 0xC0, 0x4F, 0xB9, 0x51, 0xED))
        USB_WINUSB = GUID(0xdee824ef, 0x729b, 0x4a0e, byte_array(0x9c, 0x14, 0xb7, 0x11, 0x7d, 0x33, 0xa8, 0x17))
        USB_COMPOSITE = GUID(0x36FC9E60, 0xC465, 0x11CF, byte_array(0x80, 0x56, 0x44, 0x45, 0x53, 0x54, 0x00, 0x00))
        
    def __init__(self, logging_level=logging.INFO, log_filepath: Optional[Path]=None):
        self.logging_level = logging_level
        self.log_filepath = log_filepath
        self.profile_enabled = _profile_enabled_from_env()
        logger_name = "WinUsbPyProfile" if self.profile_enabled else "WinUsbPy"
        # Profile mode always logs at DEBUG to capture timings.
        logger_level = logging.DEBUG if self.profile_enabled else self.logging_level
        self.logger = Logger(logger_name, log_file=self.log_filepath, level=logger_level).get_logger()
        self.profiler = _Profiler(self.profile_enabled, self.logger)
        if self.profile_enabled:
            self.logger.debug("WINUSB_PROFILE enabled; capturing initialization timings.")
        self.api = WinUSBApi(profiler=self.profiler)

    def get_usb_devices(self, guid:GUIDEnum, **kwargs) -> list[UsbDevice]:
        """Retrieve a dictionary of connected USB devices with their paths."""
        flags = self._compute_flags(**kwargs)
        handle = self.api.exec_function_setupapi(
            SetupDiGetClassDevs, byref(guid.value), None, None, flags
        )

        return self._enumerate_usb_devices(handle, guid)
    
    def get_usb_devices_filtered(self, guid:GUIDEnum, vid: str, pid: str, **kwargs) -> list[UsbDevice]:
        devices:list[UsbDevice] = self.get_usb_devices(guid, **kwargs)
        return [dev for dev in devices if is_device(vid, pid, dev.path)]

    def _compute_flags(self, **kwargs) -> DWORD:
        """Compute flag values based on provided keyword arguments."""
        flag_map = {
            "default": DIGCF_DEFAULT,
            "present": DIGCF_PRESENT,
            "allclasses": DIGCF_ALLCLASSES,
            "profile": DIGCF_PROFILE,
            "deviceinterface": DIGCF_DEVICE_INTERFACE,
        }
        value = sum(flag for key, flag in flag_map.items() if kwargs.get(key)) or 0x00000010
        return DWORD(value)

    def _get_winusb_interface_path_for_devnode(self, hdi, devinfo) -> Optional[str]:
        """
        Given an HDEVINFO (hdi) and SP_DEVINFO_DATA (devinfo) for a specific device,
        try to fetch the WinUSB *interface* path for that SAME device node using the
        WinUSB interface GUID (GUIDEnum.USB_WINUSB). Returns None if not present.
        """
        start = perf_counter()
        result_path: Optional[str] = None
        if_data = SpDeviceInterfaceData()
        if_data.cb_size = sizeof(if_data)

        # Restrict enumeration to THIS devnode by passing devinfo
        ok = self.api.exec_function_setupapi(
            SetupDiEnumDeviceInterfaces,
            hdi,
            byref(devinfo),
            byref(self.GUIDEnum.USB_WINUSB.value),
            DWORD(0),
            byref(if_data),
        )
        if not ok:
            self.profiler.log(
                "WinUsbPy.promote_winusb_interface",
                (perf_counter() - start) * 1000,
                extra="found=False"
            )
            return None  # this device doesn't expose USB_WINUSB (or not registered)

        # Query required size, then fetch detail
        required = DWORD(0)
        self.api.exec_function_setupapi(
            SetupDiGetDeviceInterfaceDetail, hdi, byref(if_data), None, 0, byref(required), None
        )

        detail = SpDeviceInterfaceDetailData()
        resize(detail, required.value)

        for cb_size in (8, 6, 5):  # unicode struct size compatibility
            detail.cb_size = cb_size
            ok = self.api.exec_function_setupapi(
                SetupDiGetDeviceInterfaceDetail, hdi, byref(if_data),
                byref(detail), required, byref(required), None
            )
            if ok:
                result_path = wstring_at(byref(detail, sizeof(DWORD)))
                break

        self.profiler.log(
            "WinUsbPy.promote_winusb_interface",
            (perf_counter() - start) * 1000,
            extra=f"found={bool(result_path)}"
        )
        return result_path

    def _enumerate_usb_devices(self, handle, guid:GUIDEnum) -> list[UsbDevice]:
        """Enumerate USB devices and return a list of UsbDevice objects.
           If possible, promote each to its WinUSB *interface* path so CreateFile→WinUsb_Initialize works in multi-process."""
        devices: list[UsbDevice] = []

        sp_device_interface_data: SpDeviceInterfaceData = SpDeviceInterfaceData()
        sp_device_interface_data.cb_size = sizeof(sp_device_interface_data)

        sp_device_interface_detail_data: SpDeviceInterfaceDetailData = SpDeviceInterfaceDetailData()

        sp_device_info_data: SpDevinfoData = SpDevinfoData()
        sp_device_info_data.cb_size = sizeof(sp_device_info_data)

        i = 0
        required_size = DWORD(0)
        member_index = DWORD(0)
        cb_sizes = (8, 6, 5)  # Different sizes for different architectures

        with self.profiler.time("WinUsbPy.enumerate_devices"):
            while self.api.exec_function_setupapi(
                SetupDiEnumDeviceInterfaces, handle, None, byref(guid.value),
                member_index, byref(sp_device_interface_data)
            ):
                device_start = perf_counter()
                cb_attempts = 0
                used_cb_size = None

                # First call: how big is the detail buffer?
                self.api.exec_function_setupapi(
                    SetupDiGetDeviceInterfaceDetail, handle,
                    byref(sp_device_interface_data), None, 0, byref(required_size), None
                )
                resize(sp_device_interface_detail_data, required_size.value)

                path: Optional[str] = None
                # IMPORTANT: pass sp_device_info_data to fill the devnode info
                for cb_size in cb_sizes:
                    cb_attempts += 1
                    sp_device_interface_detail_data.cb_size = cb_size
                    ret = self.api.exec_function_setupapi(
                        SetupDiGetDeviceInterfaceDetail, handle,
                        byref(sp_device_interface_data), byref(sp_device_interface_detail_data),
                        required_size, byref(required_size), byref(sp_device_info_data)
                    )
                    if ret:
                        cb_sizes = (cb_size,)
                        used_cb_size = cb_size
                        path = wstring_at(byref(sp_device_interface_detail_data, sizeof(DWORD)))
                        break

                if path is None:
                    raise ctypes.WinError()

                # Try to promote THIS device to its WinUSB *interface* path using its devnode
                winusb_path = None
                try:
                    winusb_path = self._get_winusb_interface_path_for_devnode(handle, sp_device_info_data)
                except Exception:
                    # Non-fatal; we'll fall back to the original path
                    winusb_path = None

                chosen_path = winusb_path or path  # prefer WinUSB interface path if available

                name = self._get_device_friendly_name(handle, sp_device_info_data, chosen_path)
                devices.append(UsbDevice(
                    name, chosen_path, self.api,
                    logging_level=self.logging_level, logging_filepath=self.log_filepath,
                    profiler=self.profiler
                ))

                self.profiler.log(
                    "WinUsbPy.enumerate_device",
                    (perf_counter() - device_start) * 1000,
                    extra=f"index={i} cb_attempts={cb_attempts} cb_size={used_cb_size} promoted={bool(winusb_path)}"
                )

                i += 1
                member_index = DWORD(i)
                required_size = c_ulong(0)
                resize(sp_device_interface_detail_data, sizeof(SpDeviceInterfaceDetailData))

        return devices

    def _get_device_friendly_name(self, handle, sp_device_info_data, default_name: str) -> str:
        """Retrieve the friendly name of the USB device if available."""
        start = perf_counter()
        buff_friendly_name = ctypes.create_unicode_buffer(250)
        friendly = default_name
        if self.api.exec_function_setupapi(
            SetupDiGetDeviceRegistryProperty, handle,
            byref(sp_device_info_data), SPDRP_FRIENDLYNAME,
            None, ctypes.byref(buff_friendly_name),
            ctypes.sizeof(buff_friendly_name) - 1, None
        ):
            friendly = buff_friendly_name.value

        self.profiler.log(
            "WinUsbPy.get_device_friendly_name",
            (perf_counter() - start) * 1000,
            extra=f"found={(friendly != default_name)}"
        )
        return friendly
    
    def get_last_error_code(self):
        return self.api.exec_function_kernel32(GetLastError)
