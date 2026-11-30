# System Info Reporter

Inventario local de hardware y software para Windows. La ventana está hecha con PyQt5 y los reportes salen en HTML, PDF, Excel y JSON.

© [Ez07-Code](https://github.com/Ez07-Code/System-Info)

![Ventana principal](docs/capturas/ventana.png)

El icono de la aplicación aparece en la barra de título, junto al nombre, y también en `SystemInfo.exe`.

![Icono en la barra de título](docs/capturas/titulo.png)

## Qué recopila

- Equipo: fabricante, modelo, tipo, UUID y etiqueta SMBIOS.
- Red: usuario, dominio, IPv4, MAC, puerta de enlace, DNS y cada adaptador activo.
- BIOS: fabricante, versión, fecha y número de serie.
- Procesador: modelo, generación, núcleos, caché y todos los zócalos.
- Memoria: capacidad usable y detalle de cada módulo.
- Discos físicos (tipo, bus y estado) y espacio libre de cada volumen.
- Sistema operativo: edición, compilación, instalación y último arranque.
- Impresoras.
- Programas instalados, leídos del registro de desinstalación.
- Cumplimiento: BitLocker, TPM, arranque seguro, administradores locales y reinicio pendiente.

La lista de programas ya no usa `Win32_Product`. Esa consulta es lenta y puede hacer que Windows Installer repare productos MSI.

Para guardar el reporte en una carpeta de red, el usuario actual debe tener permiso de escritura en esa carpeta.

## Uso con ventana

```bash
pip install -r requirements.txt
python InfoSystem_GUI.py
```

La carpeta inicial es `Documentos\ReportesSistema`. La empresa, el técnico y el código de activo quedan impresos en el reporte y se recuerdan en el siguiente inicio. El registro de la herramienta queda en `%LOCALAPPDATA%\SystemInfoReporter\logs\systeminfo.log`.

La ventana permite elegir las secciones, marcar o quitar todas, cancelar la generación y abrir la carpeta de salida. La recolección corre en segundo plano para que la interfaz no se congele.

## Uso silencioso

Sirve para una tarea programada. Escribe las rutas generadas en la salida estándar y devuelve `0` si creó al menos un archivo.

```bash
python InfoSystem_GUI.py --silent --output C:\Inventario --formats html,json --sections system,os,software --company "Acme" --technician "Mesa de ayuda" --asset-tag "PC-0142"
```

Las secciones válidas son: `system`, `network`, `network_adapters`, `bios`, `cpu`, `ram`, `memory_modules`, `disks`, `volumes`, `os`, `bitlocker`, `tpm`, `secure_boot`, `local_admins`, `pending_reboot`, `printers`, `software`. Con `--sections all` se recopilan todas.

BitLocker y el TPM pueden devolver "requiere administrador" si la sesión no es elevada. El arranque seguro, los administradores locales y el reinicio pendiente se leen sin elevación.

## Reportes

Cada archivo incluye la identificación del reporte (empresa, técnico y código de activo, si se indicaron), el equipo y la fecha. Si una sección falla, el error queda escrito en el reporte y el resto se genera igual.

- HTML con los valores escapados.
- PDF con una fuente de Windows para conservar acentos y eñes.
- Excel con una hoja de resumen y una hoja por cada lista.
- JSON para cargar el inventario en otro sistema.

## Instalador MSI

`installer\build.ps1` crea `dist\SystemInfo.exe` y `dist\SystemInfo.msi`. El MSI se instala por equipo en `Archivos de programa\System Info Reporter`, a nombre de Ez07-Code, y agrega un acceso en el menú Inicio. Sirve para Intune y para una directiva de instalación de software.

```powershell
powershell -ExecutionPolicy Bypass -File installer\build.ps1
msiexec /i dist\SystemInfo.msi /qn /norestart
```

La desinstalación silenciosa usa el mismo producto:

```powershell
msiexec /x dist\SystemInfo.msi /qn /norestart
```

## Firma Authenticode

SmartScreen y muchas directivas exigen un certificado de firma de código. El script firma el ejecutable antes de meterlo en el MSI y después firma el MSI, con marca de tiempo SHA-256.

Copie `installer\signing.local.ps1.example` a `installer\signing.local.ps1` y complete `SIGN_PFX` o `SIGN_THUMBPRINT`. Ese archivo no se versiona. Luego:

```powershell
powershell -ExecutionPolicy Bypass -File installer\build.ps1 -RequireSignature
```

Un certificado de la CA interna vale para una directiva de grupo solo si también se instala en Publicadores de confianza de los equipos. No elimina el aviso de SmartScreen fuera de esa organización.

## Ejecutable único

El archivo único queda en `dist\SystemInfo.exe`. Lleva el icono `SysInf.ico`, generado desde `systeminfo.png`, y el copyright de Ez07-Code en las propiedades del archivo.

```powershell
powershell -ExecutionPolicy Bypass -File installer\build.ps1
```

También se puede regenerar solo el ejecutable:

```bash
python -m PyInstaller --noconfirm SystemInfo.spec
```

## Estructura

- `InfoSystem_GUI.py`: ventana PyQt5, icono, crédito con enlace y modo `--silent`.
- `InfoSystem_backend.py`: consultas WMI, registro de Windows y cumplimiento.
- `report_generator.py`: HTML, PDF, Excel y JSON.
- `systeminfo.png` y `SysInf.ico`: icono de la ventana y del ejecutable.
- `installer\`: paquete MSI, firma y generación del icono.
- `tests\test_inventory.py`: pruebas de formato, nombres de archivo y generación de reportes.
