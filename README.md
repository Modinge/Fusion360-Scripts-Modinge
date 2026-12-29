<div align="center">
  <img src="ModingeFusion360Exporter/recursos/MODINGE-logo-19.png" alt="ModInge" width="250">

  <h2><b>Autodesk Fusion Scripts Toolbox</b></h2>
  <p>Precisión • Prototipado • Diseño CAD/CAM</p>

  <p>
    <a href="https://lnk.bio/ModInge">Portfolio & Links</a> &nbsp;&nbsp;•&nbsp;&nbsp;
    <a href="https://www.instagram.com/_modinge_/">Instagram</a> &nbsp;&nbsp;•&nbsp;&nbsp;
    <a href="https://www.linkedin.com/in/rangel-díaz-savón/">LinkedIn</a>
  </p>
</div>

---

🇬🇧 **English:** A collection of productivity scripts for Autodesk Fusion (formerly Fusion 360), developed by ModInge for mechanical designers and engineers.

🇪🇸 **Español:** Una colección de scripts de productividad para Autodesk Fusion (antes Fusion 360), desarrollados por ModInge para diseñadores e ingenieros mecánicos.

## Catalog / Catálogo

| Script | ENG | ESP | Version |
|---|---|---|---|
| [`ModingeFusion360Exporter`](ModingeFusion360Exporter) | Export the design, components and bodies to several formats in organized folders. | Exporta diseño, componentes y cuerpos a varios formatos en carpetas ordenadas. | 1.2.0 |
| [`ModingeFusion360-ParameterManagerCSVExporter`](ModingeFusion360-ParameterManagerCSVExporter) | Edit all parameters in Excel (.csv) and load them back into Fusion. | Edita todos los parámetros en Excel (.csv) y cárgalos de vuelta en Fusion. | 1.2.0 |
| [`ModingeExportador`](ModingeExportador) | ModInge internal exporter: project list, automatic version and identity-manual file names. | Exportador interno de ModInge: lista de proyectos, versión automática y nombres del manual de identidad. | 1.2.0 |

---

### 1. Modinge Fusion 360 Exporter
🇬🇧 **ENG:** Export your entire root design, each component or each body into multiple formats (STL, 3MF, STEP, IGES, F3D) automatically, in one folder per format. Optional suffix and date in the file names.

🇪🇸 **ESP:** Exporta tu diseño completo, cada componente o cada cuerpo en varios formatos (STL, 3MF, STEP, IGES, F3D) automáticamente, en una carpeta por formato. Sufijo y fecha opcionales en el nombre.

### 2. Modinge Fusion 360 Parameter Manager CSV Exporter
🇬🇧 **ENG:** Exports all parameters (name, value, equation) to a .csv file. Edit them comfortably in Excel, then import them back and the whole model updates. If a parameter can't be imported, the script lists it instead of failing silently.

🇪🇸 **ESP:** Exporta todos los parámetros (nombre, valor, ecuación) a un archivo .csv. Los editas cómodamente en Excel, los importas de vuelta y todo el modelo se actualiza. Si algún parámetro no se puede importar, el script te dice cuál.

### 3. ModInge Exporter / Exportador ModInge (internal use / uso interno)

<p align="center">
  <img src="docs/exportador-modinge-claro.png" alt="Panel del Exportador ModInge, tema claro" width="300">
  &nbsp;&nbsp;
  <img src="docs/exportador-modinge-oscuro.png" alt="Panel del Exportador ModInge, tema oscuro" width="300">
</p>

🇬🇧 **ENG:** A side panel with the ModInge identity (light and dark theme). Pick a client project or a store model (Cults3D, QvaPay), or any other folder, and it exports with the file names and folders of the ModInge identity manual. Built for ModInge's own folder structure; the interface is in Spanish.

- Next version found automatically (highest existing `vNN` + 1), or repeat the last one, or type any version.
- Optional date right after the version, in ISO format (`_2026-12-29`).
- Whole design, component by component (all formats) and body by body (STL/3MF). Hidden parts are skipped.
- Before exporting, older files of that part are moved to `99_Archivo`. **Nothing is ever deleted or overwritten.**
- The design remembers its project, part name and formats for next time.

🇪🇸 **ESP:** Panel lateral con la identidad ModInge (tema claro y oscuro). Eliges un proyecto de cliente, un modelo de tienda (Cults3D, QvaPay) u otra carpeta, y exporta con los nombres y carpetas del manual de identidad de ModInge.

- Versión siguiente automática (la mayor `vNN` + 1), o repetir la última, o escribir la que quieras.
- Fecha opcional justo después de la versión, en formato AAAA-MM-DD (`_2026-12-29`).
- Pieza completa, componente por componente (todos los formatos) y cuerpo por cuerpo (STL/3MF). Lo oculto no se exporta.
- Antes de exportar, los archivos anteriores de esa pieza pasan a `99_Archivo`. **Nunca se borra ni se sobrescribe nada.**
- El diseño recuerda su proyecto, pieza y formatos para la próxima vez.

| | File name / Nombre | Folder / Carpeta |
|---|---|---|
| Client project / Proyecto | `MOD-2026-010_Sillin_v04_2026-12-29.step` | `01_CAD\STEP` |
| Component / Componente | `MOD-2026-010_Sillin-Carcasa_v04.stl` | `02_Fabricacion\STL` |
| Store model / Tienda | `ModInge_Ford-Fusion-Snorkel_v01.3mf` | model folder / carpeta del modelo |

Default folders / Carpetas por defecto: `D:\Freelance`, `D:\ModInge\panel\datos`, `D:\ModInge\modelos-cults3d`, `D:\ModInge\modelos-qvapay`. To use other ones, copy `ajustes.ejemplo.json` as `ajustes.json`. / Para usar otras, copia `ajustes.ejemplo.json` como `ajustes.json`. More / Más: [`ModingeExportador/LEEME.txt`](ModingeExportador/LEEME.txt).

---

## How to Install / Cómo Instalar

🇬🇧 **ENGLISH**
1. Download the latest `.zip` from **Releases** (right side of this page) and extract it, or clone the repository with GitHub Desktop.
2. Open Autodesk Fusion and press `Shift + S` (`UTILITIES` > `ADD-INS` > `Scripts and Add-Ins`).
3. In the **Scripts** tab, click the green **[+]** next to "My Scripts".
4. Select the script folder (e.g. `ModingeExportador`). The folder name must stay the same as the `.py` file.
5. Click **Run**.

🇪🇸 **ESPAÑOL**
1. Descarga el último `.zip` de **Releases** (a la derecha de esta página) y descomprímelo, o clona el repositorio con GitHub Desktop.
2. Abre Autodesk Fusion y pulsa `Shift + S` (`UTILIDADES` > `COMPLEMENTOS` > `Scripts y complementos`).
3. En la pestaña **Scripts**, haz clic en el **[+]** verde junto a "Mis scripts".
4. Elige la carpeta del script (ej. `ModingeExportador`). La carpeta debe llamarse igual que el archivo `.py`.
5. Haz clic en **Ejecutar**.

---

## What's New / Novedades

**ModingeExportador 1.2.0 (new / nuevo)**
- 🇬🇧 First release: identity-manual names, automatic version, `99_Archivo`, component by component, optional date, other folder, typed version.
- 🇪🇸 Primera versión: nombres del manual, versión automática, `99_Archivo`, componente por componente, fecha opcional, otra carpeta, versión escrita a mano.

**ModingeFusion360Exporter 1.2.0**
- 🇬🇧 STEP and IGES now export each component on its own instead of repeating the whole assembly. Bodies on the root component are included. Two bodies with the same name no longer overwrite each other. Errors are listed at the end instead of a false "Export Successful". Suffix and date fields; folders created once at the start for faster exports.
- 🇪🇸 STEP e IGES exportan cada componente por separado en lugar de repetir todo el ensamble. Se incluyen los cuerpos del componente raíz. Dos cuerpos con el mismo nombre ya no se pisan. Los errores se listan al final en lugar de un falso «Export Successful». Campos de sufijo y fecha; las carpetas se crean una sola vez al inicio, así exporta más rápido.

**ModingeFusion360-ParameterManagerCSVExporter 1.2.0**
- 🇬🇧 Import reports the parameters that could not be updated.
- 🇪🇸 Al importar, indica qué parámetros no se pudieron actualizar.

---

## License / Licencia

Code under the [MIT License](LICENSE). The fonts in `ModingeExportador/recursos/fuentes` (Jost, IBM Plex Sans, IBM Plex Mono) are under the SIL Open Font License; their license files are in the same folder.

Código bajo [licencia MIT](LICENSE). Las tipografías de `ModingeExportador/recursos/fuentes` (Jost, IBM Plex Sans, IBM Plex Mono) tienen licencia SIL Open Font License; sus licencias están en la misma carpeta.

---
<div align="center">
  <i>Developed by Ing. Rangel Díaz Savón | ModInge</i>
</div>
