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

## Uso rápido (otra PC)

1. Descarga/clona esta carpeta.
2. Copia `licencia.txt.ejemplo` → `licencia.txt` y pon tu clave MAK (o `KMS:host`).
3. Abre **CMD** en la carpeta y ejecuta:

   ```cmd
   install.bat
   ```

   O pasando la clave directamente (sin crear `licencia.txt`):

   ```cmd
   install.bat -Mak "AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"
   ```

El script se auto-eleva a administrador, instala los tres productos y activa. Al final
muestra `ospp.vbs /dstatus` — debe decir **`LICENSED`**.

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
