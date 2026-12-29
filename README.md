<div align="center">
  <img src="ModingeFusion360Exporter/recursos/MODINGE-logo-19.png" alt="MODINGE Logo" width="250">
  
  <h2><b>Fusion 360 Professional Scripts Toolbox</b></h2>
  <p>Precisión • Prototipado • Diseño CAD/CAM</p>
  
  <p>
    <a href="https://lnk.bio/ModInge">🌐 Portfolio & Links</a> &nbsp;&nbsp;•&nbsp;&nbsp;
    <a href="https://www.instagram.com/_modinge_/">📸 Instagram</a> &nbsp;&nbsp;•&nbsp;&nbsp;
    <a href="https://www.linkedin.com/in/rangel-díaz-savón/">💼 LinkedIn</a> 
  </p>
</div>

---

🇬🇧 **English:** A curated collection of productivity scripts and add-ins for Autodesk Fusion 360, developed by MODINGE for mechanical designers and engineers.

🇪🇸 **Español:** Una colección de scripts y complementos de productividad para Autodesk Fusion 360, desarrollados por MODINGE para diseñadores e ingenieros mecánicos.

## 🛠️ Catalog of Scripts / Catálogo de Herramientas

### 1. Modinge Fusion 360 Exporter
🇬🇧 **ENG:** Export your entire root design or individual bodies into multiple formats (.stl, .step, .f3d, etc.) automatically into organized folders.

🇪🇸 **ESP:** Exporta tu diseño raíz completo o cuerpos individuales en múltiples formatos (.stl, .step, .f3d, etc.) automáticamente en carpetas organizadas.

### 2. Modinge Fusion360-Parameter Manager CSV Exporter
🇬🇧 **ENG:** A script that exports all parameters (name, value, equation) to an Excel file (.csv). The designer comfortably edits them in Excel, and another script button imports them back into Fusion, updating the entire model.

🇪🇸 **ESP:** Un script que exporta todos los parámetros (nombre, valor, ecuación) a un archivo de Excel (.csv). El diseñador los edita cómodamente en Excel, y otro botón del script los importa de vuelta a Fusion actualizando todo el modelo.

### 3. ModInge Exporter (internal use / uso interno)
🇬🇧 **ENG:** Side panel with the ModInge identity. Pick a client project or a store model, and it exports with the file names and folders of the ModInge identity manual (`MOD-AAAA-NNN_Pieza_vNN`), picks the next version by itself and moves older versions to `99_Archivo` (nothing is deleted). Made for ModInge's own folders.

🇪🇸 **ESP:** Panel lateral con la identidad ModInge. Eliges un proyecto o un modelo de tienda y exporta con los nombres y carpetas del manual de identidad (`MOD-AAAA-NNN_Pieza_vNN`), calcula la versión siguiente y mueve las anteriores a `99_Archivo` (no se borra nada). Pensado para las carpetas de ModInge. Ver `ModingeExportador/LEEME.txt`.

---

## ⚙️ How to Install / Cómo Instalar

🇬🇧 **ENGLISH INSTRUCTIONS**
1. Go to the **Releases** section on the right side of this page.
2. Download the latest `.zip` file and extract it.
3. Open Autodesk Fusion 360.
4. Go to `UTILITIES` > `ADD-INS` > `Scripts and Add-Ins` (or press `Shift + S`).
5. Select the **Scripts** tab and click the green **[+]** icon next to "My Scripts".
6. Navigate to the extracted folder and select the specific script folder (e.g., `ModingeFusion360Exporter`).
7. Click **Run** to use it!

<br>

🇪🇸 **INSTRUCCIONES EN ESPAÑOL**
1. Ve a la sección **Releases** en la parte derecha de esta página.
2. Descarga el último archivo `.zip` y descomprímelo.
3. Abre Autodesk Fusion 360.
4. Ve a `UTILIDADES` > `COMPLEMENTOS` > `Scripts y complementos` (o presiona `Shift + S`).
5. Selecciona la pestaña **Scripts** y haz clic en el icono verde **[+]** junto a "Mis scripts".
6. Navega hasta la carpeta extraída y selecciona la carpeta específica del script (ej. `ModingeFusion360Exporter`).
7. Haz clic en **Ejecutar** para usarlo.

## 🚀 What's New in the Latest Update

* **New text fields (Suffix and Date):** You can now add a custom suffix and the current date directly from the UI. These will be automatically applied to your exported file names.
* **Lightning-fast exports:** Folder creation logic has been optimized. Format-specific folders are now generated only once at the beginning of the process, drastically reducing total export time, especially for multi-body assemblies.
* **Smart organization:** Files maintain the `BaseName + Suffix + Date` structure and are neatly saved within their respective format folders (`STL`, `STEP`, `3MF`, etc.).

## 🚀 Novedades 

* **Nuevos campos de texto (Sufijo y Fecha):** Ahora puedes añadir un sufijo personalizado y la fecha actual directamente desde la interfaz. Estos se aplicarán automáticamente a los nombres de tus archivos exportados.
* **Exportación ultra rápida:** Se optimizó la lógica de creación de carpetas. Ahora las carpetas por formato se generan una sola vez al inicio del proceso, lo que reduce drásticamente el tiempo total de exportación, especialmente en ensamblajes con muchos cuerpos.
* **Organización inteligente:** Los archivos mantienen la estructura `NombreBase + Sufijo + Fecha` y se guardan de forma limpia dentro de sus respectivas carpetas por formato (`STL`, `STEP`, `3MF`, etc.).

  ## 🚀 Novedades de la última actualización

* 🇪🇸 Español
Corrección en STEP e IGES: Ahora los formatos CAD neutrales exportan correctamente cada componente individual de forma independiente en lugar de repetir todo el ensamblaje.

Nuevos campos (Sufijo y Fecha): Añade sufijos personalizados y fecha automática desde la interfaz.

Optimización de velocidad: Creación global de carpetas para un proceso ultra rápido.

🇬🇧 English
STEP & IGES Fix: Neutral CAD formats now correctly export each individual component independently instead of duplicating the whole assembly.

New fields (Suffix & Date): Add custom suffixes and automatic dates directly from the UI.

Speed optimization: Global folder creation for a lightning-fast export process.
---
<div align="center">
  <i>Developed by Ing. Rangel Díaz Savón | MODINGE</i>
</div>
