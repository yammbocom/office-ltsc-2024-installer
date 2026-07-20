# Office LTSC 2024 — Instalador desatendido

Despliegue reproducible de **Office LTSC Professional Plus 2024 + Visio 2024 + Project 2024**
(español, 64-bit) usando el [Office Deployment Tool](https://learn.microsoft.com/es-es/office/ltsc/2021/deploy).
Instala y activa en cualquier PC con un solo comando.

## Contenido

| Archivo | Descripción |
|--------|-------------|
| `setup.exe` | Office Deployment Tool oficial de Microsoft |
| `Configuration.xml` | Configuración exacta (productos, idioma, ajustes de guardado) |
| `Install-Office.ps1` | Motor: instala + activa + verifica estado |
| `install.bat` | Lanzador para **CMD** (instala y activa) |
| `Install-Office.bat` | Lanzador de **doble clic** |
| `1-Descargar-Offline.bat` | Pre-descarga los binarios para USB sin internet |
| `licencia.txt.ejemplo` | Plantilla para tu clave (cópiala a `licencia.txt`) |

## Modo auto-activación (instala y activa SOLO, sin teclear)

Pensado para desplegar por **USB / carpeta** sin interacción:

1. Abre `licencia.txt` y pega tus **3 claves MAK** (una por línea, sin `#`).
2. Copia **toda la carpeta** (con `licencia.txt` dentro) al USB / otra PC.
3. En la otra PC: **doble clic en `Install-Office.bat`**.

El instalador se auto-eleva, instala los 3 productos, lee `licencia.txt` y activa
automáticamente. Al final muestra un **RESUMEN**: `ACTIVADO` o `NO ACTIVADO` (con la causa).

> ⚠️ **`licencia.txt` NO se sube al repositorio** (está en `.gitignore`). Viaja solo en la
> copia física (USB/carpeta). Para desplegar por `git clone`, tendrías que incluir la clave
> en el repo — **no recomendado** (una MAK en un repo se puede filtrar/bloquear).

## Uso por CMD (alternativo)

```cmd
install.bat                                  REM usa licencia.txt si existe
install.bat -Mak "AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"   REM clave directa, sin archivo
```

El script se auto-eleva a administrador, instala y activa. Al final muestra
`ospp.vbs /dstatus` — debe decir **`LICENSED`** (si dice `OOB_GRACE`, la clave no es válida).

## Modo offline (USB sin internet)

```cmd
1-Descargar-Offline.bat      REM una sola vez, con internet -> crea Office\Data
```
Copia **toda** la carpeta (ya con `Office\Data`) al USB. En las demás PCs, `install.bat`
instala sin volver a descargar.

## ⚠️ Seguridad de la licencia

- **La clave NO está en este repo** y no debe estarlo. `licencia.txt` está en `.gitignore`.
- Una clave **MAK** filtrada puede ser bloqueada por Microsoft (límite de activaciones).
- Si publicas el repo, mantenlo así: solo el instalador viaja, la clave se pone en cada PC.

## Qué instala

- Office LTSC Professional Plus 2024 (Word, Excel, PowerPoint, Outlook, Access…)
- Visio Professional 2024
- Project Professional 2024
- Idioma **es-es**, arquitectura **64-bit**
- Excel guarda `.xlsx` y PowerPoint `.pptx` por defecto
