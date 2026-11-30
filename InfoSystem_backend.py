"""Recolección de inventario de hardware y software en Windows.

Lee WMI y el registro de desinstalación. No consulta Win32_Product: esa
clase es lenta y hace que Windows Installer compruebe cada producto MSI.
"""

import datetime
import gc
import logging
import os
import re
import socket
import time
import winreg
from pathlib import Path

import wmi

APP_NAME = "System Info Reporter"
APP_VERSION = "2.1.0"

SECTION_LABELS = {
    "system": "equipo",
    "network": "red y usuario",
    "network_adapters": "adaptadores de red",
    "bios": "BIOS",
    "cpu": "procesador",
    "ram": "memoria RAM",
    "memory_modules": "módulos de memoria",
    "disks": "discos físicos",
    "volumes": "volúmenes",
    "os": "sistema operativo",
    "printers": "impresoras",
    "software": "programas instalados",
    "bitlocker": "BitLocker",
    "tpm": "TPM",
    "secure_boot": "arranque seguro",
    "local_admins": "administradores locales",
    "pending_reboot": "reinicio pendiente",
}

LIST_KEYS = {
    "network_adapters",
    "memory_modules",
    "disks",
    "volumes",
    "printers",
    "software",
    "bitlocker",
    "local_admins",
}

CHASSIS_TYPES = {
    1: "Otro",
    2: "Desconocido",
    3: "Escritorio",
    4: "Torre baja",
    5: "Pizza box",
    6: "Mini torre",
    7: "Torre",
    8: "Portátil",
    9: "Laptop",
    10: "Notebook",
    11: "Dispositivo de mano",
    12: "Estación de acoplamiento",
    13: "Todo en uno",
    14: "Subnotebook",
    17: "Servidor",
    23: "Montaje en rack",
    24: "PC sellado",
    30: "Tableta",
    31: "Convertible",
    32: "Desmontable",
}

MEMORY_TYPES = {
    20: "DDR",
    21: "DDR2",
    24: "DDR3",
    26: "DDR4",
    30: "DDR4",
    34: "DDR5",
}

MEMORY_FORMS = {
    8: "DIMM",
    12: "SO-DIMM",
}

DISK_MEDIA = {
    0: "No especificado",
    3: "HDD",
    4: "SSD",
    5: "SCM",
}

DISK_BUS = {
    0: "Desconocido",
    1: "SCSI",
    2: "ATAPI",
    3: "ATA",
    7: "USB",
    8: "RAID",
    10: "SAS",
    11: "SATA",
    16: "Virtual",
    17: "NVMe",
}

DISK_HEALTH = {
    0: "Correcto",
    1: "Advertencia",
    2: "Con fallos",
}

PRINTER_STATUS = {
    1: "Otro",
    2: "Desconocido",
    3: "Lista",
    4: "Imprimiendo",
    5: "Calentando",
    6: "Detenida",
    7: "Sin conexión",
    8: "En pausa",
    9: "Error",
    10: "Ocupada",
}

_PLACEHOLDERS = {
    "to be filled by o.e.m.",
    "to be filled by o.e.m",
    "default string",
    "system serial number",
    "chassis serial number",
    "none",
    "not specified",
    "not applicable",
    "no asset tag",
    "no asset information",
    "fill by oem",
}

_UPDATE_RELEASES = {"update", "security update", "hotfix", "update rollup"}


class CollectionCancelled(Exception):
    """El operador canceló la recolección entre consultas."""


def log_directory():
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home()
    return root / "SystemInfoReporter" / "logs"


def log_file_path():
    return log_directory() / "systeminfo.log"


def setup_logging():
    logger = logging.getLogger("systeminfo")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    if logger.handlers:
        return logger
    try:
        log_directory().mkdir(parents=True, exist_ok=True)
        handler = logging.FileHandler(log_file_path(), encoding="utf-8")
    except OSError:
        handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logger.addHandler(handler)
    return logger


def _text(value, default="No disponible"):
    if value is None:
        return default
    text = str(value).strip()
    return text if text else default


def _identity(value):
    text = _text(value)
    if text.lower() in _PLACEHOLDERS:
        return "No disponible"
    return text


def _yes_no(value):
    return "Sí" if value else "No"


def _as_int(value):
    if value is None or value == "":
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _get(obj, name, default=None):
    if obj is None:
        return default
    try:
        value = getattr(obj, name)
    except Exception:
        return default
    return default if value is None else value


def _first(items):
    try:
        sequence = list(items)
    except Exception:
        return None
    return sequence[0] if sequence else None


def _format_gb(num_bytes):
    amount = _as_int(num_bytes)
    if amount is None or amount < 0:
        return "No disponible"
    if amount == 0:
        return "0 GB"
    gb = amount / (1024 ** 3)
    if gb >= 10 and abs(gb - round(gb)) < 0.05:
        return f"{round(gb):.0f} GB"
    if gb >= 10:
        return f"{gb:.1f} GB"
    return f"{gb:.2f} GB"


def _format_kb_cache(value):
    amount = _as_int(value)
    if not amount or amount < 0:
        return "No disponible"
    if amount >= 1024:
        return f"{amount / 1024:.1f} MB"
    return f"{amount} KB"


def _format_estimated_size(value):
    amount = _as_int(value)
    if not amount or amount < 0:
        return "No disponible"
    mb = amount / 1024
    if mb >= 1024:
        return f"{mb / 1024:.1f} GB"
    if mb >= 10:
        return f"{mb:.0f} MB"
    return f"{mb:.1f} MB"


def _format_wmi_datetime(value):
    if not value:
        return "No disponible"
    digits = "".join(character for character in str(value) if character.isdigit())
    try:
        if len(digits) >= 14:
            parsed = datetime.datetime.strptime(digits[:14], "%Y%m%d%H%M%S")
            return parsed.strftime("%Y-%m-%d %H:%M:%S")
        if len(digits) >= 8:
            parsed = datetime.datetime.strptime(digits[:8], "%Y%m%d")
            return parsed.strftime("%Y-%m-%d")
    except ValueError:
        pass
    return _text(value)


def _uptime(value):
    if not value:
        return "No disponible"
    digits = "".join(character for character in str(value) if character.isdigit())
    if len(digits) < 14:
        return "No disponible"
    try:
        boot = datetime.datetime.strptime(digits[:14], "%Y%m%d%H%M%S")
    except ValueError:
        return "No disponible"
    delta = datetime.datetime.now() - boot
    if delta.total_seconds() < 0:
        return "No disponible"
    hours, remainder = divmod(delta.seconds, 3600)
    minutes = remainder // 60
    return f"{delta.days} d {hours} h {minutes} min"


def _percent_used(total, free):
    total_amount = _as_int(total)
    free_amount = _as_int(free)
    if not total_amount:
        return "No disponible"
    used = max(total_amount - (free_amount or 0), 0)
    return f"{(used / total_amount) * 100:.1f} %"


def _join(values):
    items = [str(item) for item in values if item not in (None, "")]
    return ", ".join(items) if items else "No disponible"


def _current_user():
    try:
        return os.getlogin()
    except OSError:
        return _text(os.environ.get("USERNAME"))


def is_ipv4(value):
    text = str(value or "")
    if ":" in text:
        return False
    parts = text.split(".")
    if len(parts) != 4:
        return False
    try:
        return all(0 <= int(part) <= 255 for part in parts)
    except ValueError:
        return False


def classify_adapter(description):
    text = (description or "").lower()
    if "bluetooth" in text:
        return "Bluetooth"
    virtual_tokens = (
        "virtual",
        "hyper-v",
        "vmware",
        "virtualbox",
        "vpn",
        "tap-windows",
        "wintun",
        "wireguard",
        "loopback",
        "pseudo",
        "npcap",
        "zerotier",
        "tailscale",
        "anyconnect",
        "tunnel",
    )
    if any(token in text for token in virtual_tokens):
        return "Virtual"
    if any(token in text for token in ("wi-fi", "wifi", "wireless", "wlan", "802.11")):
        return "Wi-Fi"
    if any(token in text for token in ("ethernet", "gigabit", "gbe")):
        return "Ethernet"
    return "Otro"


def _clean_serial(value):
    text = _identity(value)
    if text == "No disponible":
        return text
    if re.fullmatch(r"(?:[A-Za-z0-9] ){3,}[A-Za-z0-9]", text):
        return text.replace(" ", "")
    return text


def detect_cpu_generation(name, manufacturer=""):
    text = name or ""
    ultra = re.search(r"Ultra\s+[3579]\s+(\d)\d{2}", text, re.IGNORECASE)
    if ultra:
        return f"Intel Core Ultra Serie {ultra.group(1)}"
    intel = re.search(r"i[3579]-(\d{3,5})", text, re.IGNORECASE)
    if intel:
        number = intel.group(1)
        if len(number) >= 4 and number.startswith("1"):
            generation = int(number[:2])
        elif len(number) == 3:
            generation = 1
        else:
            generation = int(number[0])
        return f"{generation}ª Generación"
    ryzen = re.search(r"Ryzen(?:\s+AI)?\s+[3579]\s+(\d{3,4})", text, re.IGNORECASE)
    if ryzen:
        return f"Serie Ryzen {ryzen.group(1)[0]}000"
    lowered = text.lower()
    if "xeon" in lowered:
        return "Intel Xeon"
    if "epyc" in lowered:
        return "AMD EPYC"
    if "threadripper" in lowered:
        return "AMD Threadripper"
    if "amd" in f"{manufacturer} {text}".lower() and "ryzen" in lowered:
        return "AMD Ryzen"
    return "No detectada"


def _chassis_label(enclosure):
    if enclosure is None:
        return "No disponible"
    raw_types = _get(enclosure, "ChassisTypes") or []
    try:
        code = int(list(raw_types)[0])
    except (TypeError, ValueError, IndexError):
        return "No disponible"
    return CHASSIS_TYPES.get(code, f"Código {code}")


def _section_error(key, exc):
    message = f"No se pudo obtener {SECTION_LABELS.get(key, key)}: {exc}"
    if key in LIST_KEYS:
        return [{"Error": message}]
    return {"Error": message}


def get_system_info(c):
    try:
        system = _first(c.Win32_ComputerSystem())
        if system is None:
            return {"Error": "No se encontró Win32_ComputerSystem."}
        product = _first(c.Win32_ComputerSystemProduct())
        enclosure = _first(c.Win32_SystemEnclosure())
        return {
            "Fabricante": _text(system.Manufacturer),
            "Modelo": _text(system.Model),
            "Familia": _text(system.SystemFamily),
            "Tipo de equipo": _chassis_label(enclosure),
            "UUID": _identity(_get(product, "UUID")),
            "Etiqueta de activo (SMBIOS)": _identity(_get(enclosure, "SMBIOSAssetTag")),
        }
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info del sistema: {exc}"}


def get_bios_info(c):
    try:
        bios = _first(c.Win32_BIOS())
        if bios is None:
            return {"Error": "No se encontró Win32_BIOS."}
        version = _get(bios, "SMBIOSBIOSVersion") or _get(bios, "Version")
        return {
            "Fabricante BIOS": _text(bios.Manufacturer),
            "Versión BIOS": _text(version),
            "Fecha BIOS": _format_wmi_datetime(bios.ReleaseDate),
            "Número de serie": _identity(bios.SerialNumber),
        }
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info de la BIOS: {exc}"}


def _windows_display_version():
    path = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, path) as key:
            display = _reg_value(key, "DisplayVersion")
            build = _reg_value(key, "CurrentBuild") or _reg_value(key, "CurrentBuildNumber")
            ubr = _reg_value(key, "UBR")
    except OSError:
        return None
    if not build:
        return None
    compiled = f"{build}.{ubr}" if ubr is not None else str(build)
    if display:
        return f"{display} ({compiled})"
    return compiled


def get_os_info(c):
    try:
        os_info = _first(c.Win32_OperatingSystem())
        if os_info is None:
            return {"Error": "No se encontró Win32_OperatingSystem."}
        product_type = {
            1: "Estación de trabajo",
            2: "Controlador de dominio",
            3: "Servidor",
        }.get(_as_int(os_info.ProductType), "No disponible")
        return {
            "Sistema operativo": _text(os_info.Caption),
            "Versión": _text(_windows_display_version() or os_info.Version),
            "Compilación": _text(os_info.Version),
            "Arquitectura": _text(os_info.OSArchitecture),
            "Tipo de producto": product_type,
            "Instalado": _format_wmi_datetime(os_info.InstallDate),
            "Último arranque": _format_wmi_datetime(os_info.LastBootUpTime),
            "Tiempo encendido": _uptime(os_info.LastBootUpTime),
            "Directorio de Windows": _text(os_info.WindowsDirectory),
            "Registrado a": _text(os_info.RegisteredUser),
            "Organización": _text(os_info.Organization),
        }
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info del SO: {exc}"}


def get_network_adapters(c):
    adapters = []
    try:
        configs = c.Win32_NetworkAdapterConfiguration(IPEnabled=True)
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la info de los adaptadores: {exc}"}]
    for adapter in configs:
        try:
            description = _text(adapter.Description, "Adaptador")
            addresses = list(adapter.IPAddress or [])
            subnets = list(adapter.IPSubnet or [])
            ipv4 = []
            masks = []
            for index, address in enumerate(addresses):
                if is_ipv4(address) and address != "0.0.0.0":
                    ipv4.append(address)
                    masks.append(subnets[index] if index < len(subnets) else "")
            gateways = [ip for ip in (adapter.DefaultIPGateway or []) if is_ipv4(ip)]
            dns_servers = [ip for ip in (adapter.DNSServerSearchOrder or []) if ip]
            adapters.append({
                "Nombre": description,
                "Tipo": classify_adapter(description),
                "MAC": _text(adapter.MACAddress),
                "IPv4": _join(ipv4),
                "Máscara": _join(masks),
                "Puerta de enlace": _join(gateways),
                "DNS": _join(dns_servers),
                "DHCP": _yes_no(adapter.DHCPEnabled),
            })
        except Exception as exc:
            adapters.append({"Error": f"Adaptador omitido: {exc}"})
    return adapters


def _has_address(adapter):
    return isinstance(adapter, dict) and adapter.get("IPv4") not in (None, "", "No disponible")


def _primary_adapter(adapters):
    usable = [adapter for adapter in adapters if _has_address(adapter)]
    for kind in ("Ethernet", "Wi-Fi", "Otro", "Virtual", "Bluetooth"):
        for adapter in usable:
            if adapter.get("Tipo") == kind:
                return adapter
    return usable[0] if usable else None


def get_network_info(c):
    try:
        hostname = socket.gethostname()
    except OSError:
        hostname = "No disponible"
    try:
        system = _first(c.Win32_ComputerSystem())
        if system is None:
            return {"Error": "No se encontró Win32_ComputerSystem."}
        adapters = get_network_adapters(c)
        adapter_error = ""
        if adapters and set(adapters[0]) == {"Error"}:
            adapter_error = adapters[0]["Error"]
            primary = None
            active = 0
        else:
            primary = _primary_adapter(adapters)
            active = sum(1 for adapter in adapters if _has_address(adapter))
        joined = bool(system.PartOfDomain)
        info = {
            "Hostname": _text(hostname),
            "Usuario actual": _current_user(),
            "Usuario de Windows": _text(system.UserName),
            "Unido a dominio": _yes_no(joined),
            "Dominio / grupo": _text(system.Domain if joined else system.Workgroup),
            "IPv4 principal": primary["IPv4"] if primary else "No disponible",
            "MAC principal": primary["MAC"] if primary else "No disponible",
            "Puerta de enlace": primary["Puerta de enlace"] if primary else "No disponible",
            "DNS": primary["DNS"] if primary else "No disponible",
            "Adaptadores con IP": active,
        }
        if adapter_error:
            info["Detalle de red"] = adapter_error
        return info
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info de red: {exc}"}


def get_ram_info(c):
    try:
        system = _first(c.Win32_ComputerSystem())
        modules = list(c.Win32_PhysicalMemory())
        if system is None:
            return {"Error": "No se encontró Win32_ComputerSystem."}
        installed = sum(_as_int(module.Capacity) or 0 for module in modules)
        speeds = sorted({
            speed for speed in (_as_int(module.Speed) for module in modules) if speed
        })
        return {
            "Módulos instalados": len(modules),
            "RAM instalada": _format_gb(installed) if installed else "No disponible",
            "RAM usable": _format_gb(system.TotalPhysicalMemory),
            "Velocidad": ", ".join(f"{speed} MHz" for speed in speeds) if speeds else "No disponible",
        }
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info de la RAM: {exc}"}


def get_memory_modules(c):
    modules = []
    try:
        items = list(c.Win32_PhysicalMemory())
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la info de los módulos de memoria: {exc}"}]
    for module in items:
        try:
            kind_code = _as_int(module.SMBIOSMemoryType) or _as_int(module.MemoryType)
            locator = module.DeviceLocator or module.BankLabel
            modules.append({
                "Ubicación": _text(locator),
                "Capacidad": _format_gb(module.Capacity),
                "Tipo": MEMORY_TYPES.get(kind_code or 0, "No disponible"),
                "Velocidad": f"{module.Speed} MHz" if _as_int(module.Speed) else "No disponible",
                "Fabricante": _text(module.Manufacturer),
                "Número de parte": _text(module.PartNumber),
                "Número de serie": _identity(module.SerialNumber),
                "Factor de forma": MEMORY_FORMS.get(_as_int(module.FormFactor) or 0, "No disponible"),
            })
        except Exception as exc:
            modules.append({"Error": f"Módulo omitido: {exc}"})
    return modules


def _disk_record(model, manufacturer, size, media, bus, status, serial):
    return {
        "Modelo": _text(model),
        "Fabricante": _text(manufacturer),
        "Capacidad": _format_gb(size),
        "Tipo de medio": _text(media),
        "Bus": _text(bus),
        "Estado": _text(status),
        "Número de serie": _clean_serial(serial),
    }


def _disks_from_storage():
    try:
        storage = wmi.WMI(namespace=r"root\Microsoft\Windows\Storage")
        physical = list(storage.MSFT_PhysicalDisk())
    except Exception:
        return None
    if not physical:
        return None
    disks = []
    for disk in physical:
        try:
            media_code = _as_int(_get(disk, "MediaType"))
            bus_code = _as_int(_get(disk, "BusType"))
            health_code = _as_int(_get(disk, "HealthStatus"))
            if bus_code is None:
                bus = "No disponible"
            else:
                bus = DISK_BUS.get(bus_code, f"Bus {bus_code}")
            disks.append(_disk_record(
                _get(disk, "FriendlyName") or _get(disk, "Model"),
                _get(disk, "Manufacturer"),
                _get(disk, "Size"),
                DISK_MEDIA.get(media_code, "No especificado") if media_code is not None else "No especificado",
                bus,
                DISK_HEALTH.get(health_code, "No disponible") if health_code is not None else "No disponible",
                _get(disk, "SerialNumber"),
            ))
        except Exception as exc:
            disks.append({"Error": f"Disco omitido: {exc}"})
    return disks or None


def _disks_from_diskdrive():
    try:
        drives = list(wmi.WMI().Win32_DiskDrive())
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la info de los discos: {exc}"}]
    disks = []
    for disk in drives:
        try:
            disks.append(_disk_record(
                disk.Model,
                disk.Manufacturer,
                disk.Size,
                disk.MediaType,
                disk.InterfaceType,
                disk.Status,
                disk.SerialNumber,
            ))
        except Exception as exc:
            disks.append({"Error": f"Disco omitido: {exc}"})
    return disks


def get_disk_info(c=None):
    detailed = _disks_from_storage()
    if detailed:
        return detailed
    return _disks_from_diskdrive()


def get_volume_info(c):
    volumes = []
    try:
        logical_disks = list(c.Win32_LogicalDisk())
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la info de los volúmenes: {exc}"}]
    kinds = {2: "Extraíble", 3: "Local"}
    for disk in logical_disks:
        kind = _as_int(disk.DriveType)
        if kind not in kinds:
            continue
        try:
            volumes.append({
                "Unidad": _text(disk.DeviceID),
                "Etiqueta": _text(disk.VolumeName, ""),
                "Tipo": kinds[kind],
                "Sistema de archivos": _text(disk.FileSystem),
                "Capacidad": _format_gb(disk.Size),
                "Espacio libre": _format_gb(disk.FreeSpace),
                "Uso": _percent_used(disk.Size, disk.FreeSpace),
            })
        except Exception as exc:
            volumes.append({"Error": f"Volumen omitido: {exc}"})
    return volumes


def get_cpu_info(c):
    try:
        processors = list(c.Win32_Processor())
        if not processors:
            return {"Error": "No se encontró un procesador."}
        primary = processors[0]
        name = _text(primary.Name)
        manufacturer = _text(primary.Manufacturer)
        cores = sum(_as_int(processor.NumberOfCores) or 0 for processor in processors)
        logical = sum(_as_int(processor.NumberOfLogicalProcessors) or 0 for processor in processors)
        info = {
            "Procesador": name,
            "Generación / serie": detect_cpu_generation(name, manufacturer),
            "Fabricante": manufacturer,
            "Zócalos": len(processors),
            "Núcleos físicos": cores,
            "Procesadores lógicos": logical,
            "Velocidad máxima": (
                f"{_as_int(primary.MaxClockSpeed)} MHz"
                if _as_int(primary.MaxClockSpeed)
                else "No disponible"
            ),
            "Caché L2": _format_kb_cache(primary.L2CacheSize),
            "Caché L3": _format_kb_cache(primary.L3CacheSize),
        }
        if len(processors) > 1:
            info["Detalle de zócalos"] = " | ".join(_text(processor.Name) for processor in processors)
        return info
    except Exception as exc:
        return {"Error": f"No se pudo obtener la info del procesador: {exc}"}


def _reg_value(key, name):
    try:
        value, _kind = winreg.QueryValueEx(key, name)
    except OSError:
        return None
    return value


def _walk_uninstall(hive, access):
    path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
    try:
        root = winreg.OpenKey(hive, path, 0, access)
    except OSError:
        return False
    try:
        index = 0
        while True:
            try:
                subname = winreg.EnumKey(root, index)
            except OSError:
                break
            index += 1
            try:
                subkey = winreg.OpenKey(root, subname, 0, access)
            except OSError:
                continue
            try:
                yield subkey
            finally:
                winreg.CloseKey(subkey)
    finally:
        winreg.CloseKey(root)
    return True


def _iter_uninstall_keys():
    opened_any = False
    machine_opened = False
    for access in (
        winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
        winreg.KEY_READ | winreg.KEY_WOW64_32KEY,
    ):
        if (yield from _walk_uninstall(winreg.HKEY_LOCAL_MACHINE, access)):
            machine_opened = True
            opened_any = True
    if not machine_opened and (yield from _walk_uninstall(winreg.HKEY_LOCAL_MACHINE, winreg.KEY_READ)):
        opened_any = True
    if (yield from _walk_uninstall(winreg.HKEY_CURRENT_USER, winreg.KEY_READ)):
        opened_any = True
    if not opened_any:
        raise OSError("No se pudo abrir el registro de desinstalación.")


def get_installed_software(c=None):
    """Inventario desde las claves Uninstall. Ignora el argumento WMI."""
    found = {}
    try:
        keys = _iter_uninstall_keys()
        for subkey in keys:
            name = _reg_value(subkey, "DisplayName")
            if not name:
                continue
            display_name = str(name).strip()
            if not display_name:
                continue
            if _reg_value(subkey, "SystemComponent") == 1:
                continue
            if _reg_value(subkey, "ParentKeyName"):
                continue
            release = str(_reg_value(subkey, "ReleaseType") or "").casefold()
            if release in _UPDATE_RELEASES:
                continue
            lowered = display_name.casefold()
            if lowered.startswith(("update for ", "security update", "hotfix")):
                continue
            version = _text(_reg_value(subkey, "DisplayVersion"), "N/A")
            publisher = _text(_reg_value(subkey, "Publisher"), "N/A")
            record = {
                "Nombre": display_name,
                "Versión": version,
                "Vendedor": publisher,
                "Fecha de instalación": _format_wmi_datetime(_reg_value(subkey, "InstallDate")),
                "Tamaño": _format_estimated_size(_reg_value(subkey, "EstimatedSize")),
            }
            dedupe = display_name.casefold()
            existing = found.get(dedupe)
            if existing and existing["Versión"] not in ("", "N/A") and version == "N/A":
                continue
            found[dedupe] = record
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la lista de programas: {exc}"}]
    return sorted(found.values(), key=lambda item: item["Nombre"].casefold())


def get_installed_printers(c):
    printers = []
    try:
        items = list(c.Win32_Printer())
    except Exception as exc:
        return [{"Error": f"No se pudo obtener la lista de impresoras: {exc}"}]
    for printer in items:
        try:
            status_code = _as_int(printer.PrinterStatus) or _as_int(_get(printer, "ExtendedPrinterStatus"))
            status = PRINTER_STATUS.get(status_code or 0, "No disponible")
            if printer.WorkOffline:
                status = "Sin conexión"
            printers.append({
                "Nombre": _text(printer.Name),
                "Controlador": _text(printer.DriverName),
                "Puerto": _text(printer.PortName),
                "Predeterminada": _yes_no(printer.Default),
                "Compartida": _yes_no(printer.Shared),
                "En red": _yes_no(printer.Network),
                "Estado": status,
            })
        except Exception as exc:
            printers.append({"Error": f"Impresora omitida: {exc}"})
    return printers


BITLOCKER_PROTECTION = {
    0: "Desprotegido",
    1: "Protegido",
    2: "Desconocido",
}

BITLOCKER_CONVERSION = {
    0: "Descifrado",
    1: "Cifrado",
    2: "Cifrando",
    3: "Descifrando",
    4: "Cifrado en pausa",
    5: "Descifrado en pausa",
}

BITLOCKER_METHOD = {
    0: "Ninguno",
    1: "AES-128 con difusor",
    2: "AES-256 con difusor",
    3: "AES-128",
    4: "AES-256",
    5: "Hardware",
    6: "XTS-AES 128",
    7: "XTS-AES 256",
}

BITLOCKER_VOLUME = {
    0: "Sistema operativo",
    1: "Disco fijo",
    2: "Extraíble",
}

REBOOT_REASONS = (
    ("archivos", "Archivos pendientes de renombrar"),
    ("cbs", "Mantenimiento de componentes (CBS)"),
    ("windows_update", "Windows Update"),
    ("rename", "Cambio de nombre del equipo"),
    ("sccm", "Configuration Manager"),
)

REBOOT_FIELDS = (
    ("archivos", "Archivos por renombrar"),
    ("cbs", "Servicios de componentes"),
    ("windows_update", "Windows Update"),
    ("rename", "Cambio de nombre"),
    ("sccm", "Configuration Manager"),
)

SID_TYPES = {
    1: "Usuario",
    2: "Grupo",
    3: "Dominio",
    4: "Alias",
    5: "Grupo conocido",
    6: "Cuenta eliminada",
    8: "Desconocido",
    9: "Equipo",
}


def _access_denied(exc):
    text = str(exc).lower()
    markers = (
        "access is denied",
        "acceso denegado",
        "0x80041003",
        "wbem_e_access_denied",
        "privilege",
    )
    return any(marker in text for marker in markers)


def _method_outputs(obj, method_name):
    method = getattr(obj, method_name, None)
    if not callable(method):
        return {}
    values = method()
    names = [name for name, _is_array in getattr(method, "out_parameter_names", [])]
    if values is None:
        return {}
    if not isinstance(values, tuple):
        values = (values,)
    return {name: value for name, value in zip(names, values)}


def _mapped_label(table, value):
    code = _as_int(value)
    if code is None:
        return "No disponible"
    return table.get(code, f"Código {code}")


def _percent_text(value):
    amount = _as_int(value)
    if amount is None:
        return "No disponible"
    return f"{amount} %"


def _bitlocker_letter(volume):
    letter = _get(volume, "DriveLetter")
    if isinstance(letter, str) and letter.strip():
        return letter.strip()
    try:
        found = _method_outputs(volume, "GetDriveLetter").get("DriveLetter")
    except Exception:
        found = None
    if isinstance(found, str) and found.strip():
        return found.strip()
    return _text(_get(volume, "DeviceID"), "Sin letra")


def get_bitlocker_info(c=None):
    try:
        connection = wmi.WMI(namespace=r"root\CIMV2\Security\MicrosoftVolumeEncryption")
        volumes = list(connection.Win32_EncryptableVolume())
    except Exception as exc:
        if _access_denied(exc):
            return [{"Error": "BitLocker requiere ejecutar la herramienta como administrador."}]
        return [{"Error": f"No se pudo obtener BitLocker: {exc}"}]
    rows = []
    for volume in volumes:
        try:
            protection = _method_outputs(volume, "GetProtectionStatus")
            conversion = _method_outputs(volume, "GetConversionStatus")
            method = _method_outputs(volume, "GetEncryptionMethod")
            volume_type = _get(volume, "VolumeType")
            if volume_type is None:
                volume_type = _method_outputs(volume, "GetVolumeType").get("VolumeType")
            rows.append({
                "Unidad": _bitlocker_letter(volume),
                "Tipo": _mapped_label(BITLOCKER_VOLUME, volume_type),
                "Protección": _mapped_label(BITLOCKER_PROTECTION, protection.get("ProtectionStatus")),
                "Estado": _mapped_label(BITLOCKER_CONVERSION, conversion.get("ConversionStatus")),
                "Porcentaje": _percent_text(conversion.get("EncryptionPercentage")),
                "Método": _mapped_label(BITLOCKER_METHOD, method.get("EncryptionMethod")),
            })
        except Exception as exc:
            if _access_denied(exc):
                return [{"Error": "BitLocker requiere ejecutar la herramienta como administrador."}]
            rows.append({"Error": f"Volumen de BitLocker omitido: {exc}"})
    return rows


def _tpm_yes_no(device, property_name, method_name, output_name):
    raw = _get(device, property_name)
    if raw is not None:
        return _yes_no(raw)
    try:
        outputs = _method_outputs(device, method_name)
    except Exception as exc:
        if _access_denied(exc):
            return "No se pudo consultar"
        return "No disponible"
    if output_name in outputs:
        return _yes_no(outputs.get(output_name))
    return "No disponible"


def get_tpm_info(c=None):
    try:
        connection = wmi.WMI(namespace=r"root\CIMV2\Security\MicrosoftTpm")
        devices = list(connection.Win32_Tpm())
    except Exception as exc:
        if _access_denied(exc):
            return {"Error": "El TPM requiere ejecutar la herramienta como administrador."}
        return {"Error": f"No se pudo obtener el TPM: {exc}"}
    if not devices:
        return {
            "Presente": "No",
            "Habilitado": "No",
            "Activado": "No",
            "Con propietario": "No",
            "Versión": "No disponible",
            "Fabricante": "No disponible",
            "Versión del fabricante": "No disponible",
        }
    device = devices[0]
    return {
        "Presente": "Sí",
        "Habilitado": _tpm_yes_no(device, "IsEnabled_InitialValue", "IsEnabled", "IsEnabled"),
        "Activado": _tpm_yes_no(device, "IsActivated_InitialValue", "IsActivated", "IsActivated"),
        "Con propietario": _tpm_yes_no(device, "IsOwned_InitialValue", "IsOwned", "IsOwned"),
        "Versión": _text(_get(device, "SpecVersion")),
        "Fabricante": _text(_get(device, "ManufacturerIdTxt") or _get(device, "ManufacturerVersionInfo")),
        "Versión del fabricante": _text(_get(device, "ManufacturerVersion")),
    }


def _registry_key_exists(root, path):
    try:
        key = winreg.OpenKey(root, path)
    except FileNotFoundError:
        return False
    except OSError as exc:
        if getattr(exc, "winerror", None) == 5:
            return None
        return False
    else:
        winreg.CloseKey(key)
        return True


def get_secure_boot_info(c=None):
    secure_boot_key = r"SYSTEM\CurrentControlSet\Control\SecureBoot"
    firmware_present = _registry_key_exists(winreg.HKEY_LOCAL_MACHINE, secure_boot_key)
    if firmware_present is None:
        firmware = "No se pudo consultar"
    elif firmware_present:
        firmware = "UEFI"
    else:
        firmware = "BIOS heredada"
    state = "No disponible"
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, secure_boot_key + r"\State") as key:
            value, _kind = winreg.QueryValueEx(key, "UEFISecureBootEnabled")
        state = "Activado" if int(value) == 1 else "Desactivado"
    except FileNotFoundError:
        state = "No disponible"
    except OSError as exc:
        if getattr(exc, "winerror", None) == 5:
            state = "No se pudo consultar"
    except (TypeError, ValueError):
        state = "No disponible"
    return {
        "Firmware": firmware,
        "Arranque seguro": state,
    }


def _reboot_value_present(path, name):
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, path) as key:
            value, _kind = winreg.QueryValueEx(key, name)
    except FileNotFoundError:
        return False
    except OSError as exc:
        if getattr(exc, "winerror", None) == 5:
            return None
        return False
    if value is None:
        return False
    if isinstance(value, (bytes, str, list, tuple)):
        return len(value) > 0
    try:
        return int(value) != 0
    except (TypeError, ValueError):
        return bool(value)


def collect_reboot_signals():
    signals = {
        "archivos": _reboot_value_present(
            r"SYSTEM\CurrentControlSet\Control\Session Manager",
            "PendingFileRenameOperations",
        ),
        "cbs": _registry_key_exists(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending",
        ),
        "windows_update": _registry_key_exists(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired",
        ),
        "sccm": _reboot_value_present(
            r"SOFTWARE\Microsoft\SMS\Mobile Client\Reboot Management\RebootData",
            "RebootPending",
        ),
        "rename": False,
    }
    try:
        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName",
        ) as key:
            pending, _kind = winreg.QueryValueEx(key, "ComputerName")
        with winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName",
        ) as key:
            active, _kind = winreg.QueryValueEx(key, "ComputerName")
        signals["rename"] = str(pending).strip().casefold() != str(active).strip().casefold()
    except OSError as exc:
        signals["rename"] = None if getattr(exc, "winerror", None) == 5 else False
    if signals["sccm"] is False:
        pending_key = _registry_key_exists(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\SMS\Mobile Client\RebootPending",
        )
        if pending_key:
            signals["sccm"] = True
        elif pending_key is None:
            signals["sccm"] = None
    return signals


def describe_pending_reboot(signals):
    reasons = [label for key, label in REBOOT_REASONS if signals.get(key) is True]
    unknown = any(signals.get(key) is None for key, _label in REBOOT_REASONS)
    if reasons:
        pending = "Sí"
    elif unknown:
        pending = "No confirmado"
    else:
        pending = "No"

    def cell(key):
        value = signals.get(key)
        if value is None:
            return "No se pudo consultar"
        return "Sí" if value else "No"

    summary = {"Reinicio pendiente": pending}
    for key, label in REBOOT_FIELDS:
        summary[label] = cell(key)
    summary["Motivos"] = ", ".join(reasons) if reasons else "Ninguno"
    return summary


def get_pending_reboot(c=None):
    try:
        return describe_pending_reboot(collect_reboot_signals())
    except Exception as exc:
        return {"Error": f"No se pudo consultar el reinicio pendiente: {exc}"}


def get_local_admins(c=None):
    try:
        import win32net
        import win32security
    except ImportError as exc:
        return [{"Error": f"pywin32 no está disponible: {exc}"}]
    try:
        group_sid = win32security.ConvertStringSidToSid("S-1-5-32-544")
        group_name, _domain, _kind = win32security.LookupAccountSid(None, group_sid)
        listed = win32net.NetLocalGroupGetMembers(None, group_name, 2)
        members = listed[0] if isinstance(listed, tuple) else listed
    except Exception as exc:
        return [{"Error": f"No se pudo leer el grupo de administradores locales: {exc}"}]
    rows = []
    for member in members:
        try:
            sid = member["sid"]
            sid_text = win32security.ConvertSidToStringSid(sid)
            account = member.get("domainandname") or ""
            if not account:
                try:
                    name, domain, _kind = win32security.LookupAccountSid(None, sid)
                    account = f"{domain}\\{name}" if domain else name
                except Exception:
                    account = sid_text
            kind = SID_TYPES.get(int(member.get("sidusage") or 0), "Otro")
            rows.append({"Cuenta": account, "Tipo": kind, "SID": sid_text})
        except Exception as exc:
            rows.append({"Error": f"Miembro omitido: {exc}"})
    rows.sort(key=lambda item: str(item.get("Cuenta", item.get("Error", ""))).casefold())
    return rows


COLLECTORS = {
    "system": get_system_info,
    "network": get_network_info,
    "network_adapters": get_network_adapters,
    "bios": get_bios_info,
    "cpu": get_cpu_info,
    "ram": get_ram_info,
    "memory_modules": get_memory_modules,
    "disks": get_disk_info,
    "volumes": get_volume_info,
    "os": get_os_info,
    "printers": get_installed_printers,
    "software": get_installed_software,
    "bitlocker": get_bitlocker_info,
    "tpm": get_tpm_info,
    "secure_boot": get_secure_boot_info,
    "local_admins": get_local_admins,
    "pending_reboot": get_pending_reboot,
}


def _section_has_error(payload):
    if isinstance(payload, dict):
        return "Error" in payload and len(payload) == 1
    if isinstance(payload, list) and len(payload) == 1 and isinstance(payload[0], dict):
        return set(payload[0]) == {"Error"}
    return False


def collect(section_keys, progress=None, cancel_event=None):
    """Recoge las secciones pedidas. Debe llamarse desde el hilo de trabajo."""
    logger = setup_logging()
    import pythoncom

    pythoncom.CoInitialize()
    connection = None
    started = time.perf_counter()
    total = len(section_keys)
    data = {}
    try:
        logger.info("Inicio de recolección %s %s", APP_NAME, APP_VERSION)
        if progress:
            progress(0, total, "Conectando con WMI...")
        connection = wmi.WMI()
        for index, key in enumerate(section_keys, start=1):
            if cancel_event is not None and cancel_event.is_set():
                raise CollectionCancelled()
            if key not in COLLECTORS:
                raise KeyError(f"Sección desconocida: {key}")
            label = SECTION_LABELS.get(key, key)
            if progress:
                progress(index - 1, total, f"Obteniendo {label}...")
            section_started = time.perf_counter()
            try:
                payload = COLLECTORS[key](connection)
            except Exception as exc:
                logger.exception("Sección %s falló", key)
                payload = _section_error(key, exc)
            elapsed = time.perf_counter() - section_started
            if _section_has_error(payload):
                message = payload["Error"] if isinstance(payload, dict) else payload[0]["Error"]
                logger.error("Sección %s: %s", key, message)
            else:
                logger.info("Sección %s lista en %.2f s", key, elapsed)
            data[key] = payload
            if progress:
                progress(index, total, f"{label} listo ({elapsed:.1f} s)")
        return data
    finally:
        # Suelta los objetos COM antes de cerrar el apartamento. Si no, pywin32
        # escribe avisos al liberar IUnknown con el apartamento ya cerrado.
        connection = None
        gc.collect()
        pythoncom.CoUninitialize()
        logger.info("Recolección finalizada en %.2f s", time.perf_counter() - started)
