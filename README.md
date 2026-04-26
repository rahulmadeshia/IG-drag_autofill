# IG-drag_autofill

An Excel-like interactive grid plugin that enables drag and fill functionality in columns. 

## Features
- Drag to fill values down a column in an Oracle APEX Interactive Grid
- Mimics Excel autofill behavior

## Getting Started
INSTALLATION
 *
 *  1. Upload:  Shared Components ▶ Static Application Files ▶ Upload
 *
 *  2. Reference on your page:
 *       Page ▶ JavaScript ▶ File URLs
 *         #APP_FILES#ig_drag_fill.js
 *
 *  3. Set a Static ID on your Interactive Grid region (e.g. "EMP_GRID")
 *     then add to  Page ▶ Execute when Page Loads:
 *
 *       igDragFill.init({ regionStaticId: 'EMP_GRID' });
 *
 * ALL OPTIONS
 *   igDragFill.init({
 *       regionStaticId : 'EMP_GRID',               // REQUIRED
 *       handleColor    : '#0563C1',                 // square colour
 *       handleSize     : 8,                         // square px size
 *       highlightColor : 'rgba(5,99,193,0.18)',     // drag overlay
 *       autoSave       : false                      // save after fill?
 *   });
 */

## License
This project is licensed under the MIT License. See LICENSE for details.
