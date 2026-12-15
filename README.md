# Office LTSC 2024 — Instalador de un solo comando

Despliegue reproducible de **Office LTSC Professional Plus 2024 + Visio 2024 + Project 2024**
(español, 64-bit) usando el [Office Deployment Tool](https://learn.microsoft.com/es-es/office/ltsc/2021/deploy).

**Un comando y ya.** Sin menús, sin pasos manuales, sin segunda herramienta.

## Instalación

PowerShell como administrador:

```powershell
irm https://raw.githubusercontent.com/yammbocom/office-ltsc-2024-installer/main/get.ps1 | iex
```

El script hace todo solo:

1. Se eleva a administrador (pide UAC una vez).
2. Descarga el paquete de trabajo.
3. **Cierra a la fuerza** cualquier proceso de Office abierto.
4. Instala en modo desatendido.
5. **Activa de forma permanente** con Ohook (Microsoft Activation Scripts, verificado por SHA-256).
6. Comprueba el hook y el estado de licencia y muestra un **RESUMEN**: `ACTIVADO` o `NO ACTIVADO`.

## Contenido

| Archivo | Descripción |
|--------|-------------|
| `get.ps1` | Lanzador del one-liner (descarga y ejecuta `Instalar.ps1`) |
| `Instalar.ps1` | Instalador completo: eleva, cierra Office, instala, activa y verifica |
| `Instalar-Office.bat` | Doble clic para el mismo proceso (sin escribir nada) |
| `chequear.bat` | Solo comprueba la licencia, no instala nada |
| `install.bat` | Lanzador para CMD con argumentos |
| `1-Descargar-Offline.bat` | Pre-descarga los binarios para USB sin internet |
| `Configuration.xml` | Configuración del ODT (productos, idioma, ajustes de guardado) |
| `setup.exe` | Office Deployment Tool oficial de Microsoft |
| `Install-Office.ps1` | Compatibilidad: redirige a `Instalar.ps1` |
| `licencia.txt.ejemplo` | Plantilla por si prefieres activar con tu clave MAK |

## Desde carpeta o USB

Doble clic en `Instalar-Office.bat`. Es el mismo flujo completo, con o sin internet.

## Modo offline (USB sin internet)

```cmd
1-Descargar-Offline.bat      REM una sola vez, con internet -> crea Office\Data
```
Copia **toda** la carpeta (ya con `Office\Data`) al USB. En las demás PCs, `Instalar-Office.bat`
instala desde el USB sin descargar y activa igual.

## Activación alternativa (MAK / KMS)

Por defecto se activa con Ohook (no pide nada). Si prefieres claves propias:

```cmd
install.bat -Activar Mak -Mak "AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"
install.bat -Activar Kms -KmsHost kms.midominio.local
install.bat -Activar Ninguna          REM solo instalar
```

O deja tus claves en `licencia.txt` (una por línea) y el instalador las detecta solo.
`licencia.txt` está en `.gitignore`: no se sube al repo.

## Qué instala

- Office LTSC Professional Plus 2024 (Word, Excel, PowerPoint, Outlook, Access…)
- Visio Professional 2024
- Project Professional 2024
- Idioma **es-es**, arquitectura **64-bit**
- Excel guarda `.xlsx` y PowerPoint `.pptx` por defecto
- `RemoveMSI` activo: retira instalaciones MSI previas de Office
- `FORCEAPPSHUTDOWN` activo: nada de diálogos por archivos abiertos

## Verificar

Doble clic en `chequear.bat` (o `Instalar.ps1 -Chequear`) para un diagnóstico rápido sin instalar.
También a mano:

```cmd
cscript "%ProgramFiles%\Microsoft Office\Office16\OSPP.VBS" /dstatus
```
Debe decir `LICENSED`. Si dice `OOB_GRACE`, la activación permanente no quedó aplicada.
Log completo en `%ProgramData%\OfficeLTSC\*.log`.

## Requisitos

- Windows 10/11 64-bit, 6 GB libres, administrador
- Con internet, o preparar el USB con `1-Descargar-Offline.bat`

## Notas sobre licencia

- La activación por Ohook es permanente y local: no depende de claves ni servidores.
- Una clave **MAK** filtrada puede ser bloqueada por Microsoft, por eso las claves no viajan en el repo.
- Ohook puede requerir desactivar Smart App Control en Windows 11 (el script avisa si aplica).
