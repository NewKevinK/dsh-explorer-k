/**
 * Browser half of the Windows 11 explorer bundle.
 *
 * Registers `main` (the centre panel) and `sidebar.panellist` (the left-rail
 * "Explorador" entry) under one id, mirroring the files-editor bundle's
 * registration shape. The panel is a Windows 11-style file explorer: folder
 * and file tabs with independent history, breadcrumbs, a command bar, quick
 * access + pinned folders + drives, drag & drop / clipboard uploads, a
 * Windows 11 context menu (right-click / long-press), and viewers for images,
 * PDF, video, text/code, and Office documents.
 *
 * React is resolved from the browser module table inside the factory; `mammoth`,
 * `xlsx`, and `jszip` are bundled in by esbuild for the quick Office renders.
 */
import type * as ReactNS from 'react'
import mammoth from 'mammoth'
import * as XLSX from 'xlsx'
import JSZip from 'jszip'

const loaderSink = (globalThis as { __ModuleLoader__?: { load(definition: { id: string; factory(require: (id: string) => any): { inject: string[]; apply(ctx: any): void } }): void } }).__ModuleLoader__
if (loaderSink === undefined) throw new Error('win11-explorer: window.__ModuleLoader__ is missing (booted outside the web shell?)')

loaderSink.load({
  id: '@local/dsh-plugin-win11-explorer',
  factory(require) {
    const React = require('react') as typeof ReactNS
    const h: any = React.createElement
    const { useState, useEffect, useRef, useMemo, Fragment } = React

    /** Route prefix owned by the Host half. */
    const API = '/win11-explorer'
    /** Shared identity of the main panel and its sidebar row. */
    const PANEL_ID = 'win11-explorer'
    /** Copy namespace. */
    const NS = 'win11Explorer'
    /** localStorage keys. */
    const LS_PINS = 'dsh.win11Explorer.pins'
    const LS_VIEW = 'dsh.win11Explorer.view'
    const LS_CMD = 'dsh.win11Explorer.commandbar'

    const EN: Record<string, string> = {
      panel: 'Explorador',
      'new.tab': 'New tab',
      'close.tab': 'Close tab',
      back: 'Back',
      forward: 'Forward',
      up: 'Up one level',
      'path.placeholder': 'C:\\Users\\<username>\\Documents',
      new: 'New',
      'new.folder': 'Folder',
      'new.txt': 'Text document (.txt)',
      'new.md': 'Markdown (.md)',
      'new.html': 'HTML page (.html)',
      'new.bat': 'Script (.bat)',
      cut: 'Cut',
      copy: 'Copy',
      paste: 'Paste',
      rename: 'Rename',
      delete: 'Delete',
      attach: 'Attach / Upload',
      sort: 'Sort',
      'sort.name': 'Name',
      'sort.date': 'Date',
      'sort.type': 'Type',
      'sort.size': 'Size',
      'view.details': 'Details',
      'view.icons': 'Large icons',
      props: 'Properties',
      'cmd.hide': 'Hide command bar',
      'cmd.show': 'Show command bar',
      pinned: 'Pinned',
      quick: 'Quick access',
      thispc: 'This PC',
      'quick.workspace': 'DSH Workspace',
      'quick.desktop': 'Desktop',
      'quick.downloads': 'Downloads',
      'quick.documents': 'Documents',
      'quick.pictures': 'Pictures',
      pin: 'Pin to Quick access',
      unpin: 'Unpin from Quick access',
      'ctx.open': 'Open in new tab',
      'ctx.run': 'Run',
      'ctx.download': 'Download',
      'ctx.downloadZip': 'Download as .zip',
      'ctx.rar': 'Compress to .rar',
      'ctx.zip': 'Compress to .zip',
      'ctx.extractHere': 'Extract here',
      'ctx.extractFolder': 'Extract into folder',
      'confirm.delete': 'Delete "{name}"? This cannot be undone.',
      'col.name': 'Name',
      'col.date': 'Date modified',
      'col.type': 'Type',
      'col.size': 'Size',
      'empty.folder': 'This folder is empty.',
      loading: 'Loading…',
      retry: 'Retry',
      cancel: 'Cancel',
      create: 'Create',
      save: 'Save',
      saving: 'Saving…',
      saved: 'Saved',
      unsaved: 'Unsaved changes',
      run: 'Run',
      running: 'Running…',
      'exit.code': 'Exit code',
      code: 'Code',
      plain: 'Plain view',
      'office.title': 'How do you want to open this document?',
      'office.pdf': 'Exact Office view (PDF)',
      'office.quick': 'Quick browser view',
      'office.converting': 'Converting with Office…',
      'image.download': 'Download',
      'image.zoomIn': 'Zoom in',
      'image.zoomOut': 'Zoom out',
      'image.reset': 'Reset zoom',
      'toast.uploaded': 'Uploaded',
      'toast.created': 'Created',
      'toast.moved': 'Moved',
      'toast.copied': 'Copied',
      'toast.pasted': 'Pasted',
      'toast.deleted': 'Deleted',
      'toast.archived': 'Archive created',
      'toast.extracted': 'Extracted',
      'toast.pinned': 'Pinned',
      'toast.unpinned': 'Unpinned',
      'toast.renamed': 'Renamed',
      'toast.runDone': 'Finished',
      'toast.copiedPath': 'Path copied',
      'name.placeholder': 'Name',
      'folder.name.placeholder': 'Folder name',
      'error.network': 'The Harness server could not be reached.',
      'error.http': 'Request failed with status',
      'error.auth': 'The session is not authenticated. Reload this page.',
      'error.denied': 'Permission denied for that path.',
      'error.notFound': 'That file or folder does not exist.',
      'error.alreadyExists': 'A file or folder with that name already exists.',
      'error.invalidName': 'Use a plain name: no slashes, no "..", no reserved characters.',
      'error.tooLarge': 'The file is too large for the editor.',
      'error.notText': 'That file is not UTF-8 text.',
      'error.generic': 'The operation failed.',
      'error.protected': 'That location is protected and cannot be deleted.',
      'drop.hint': 'Drop files to upload them here',
      'sidebar.toggle': 'Show or hide folders',
      'empty.tabs': 'No tabs open.',
      'open.folder': 'Open a folder',
      'no.preview': 'No preview available for this file.',
      'details.title': 'Properties',
      'details.path': 'Path',
      'details.size': 'Size',
      'details.created': 'Created',
      'details.modified': 'Modified',
      'details.type': 'Type',
      'sheet': 'Sheet',
      'slide': 'Slide',
      'run.console': 'Output',
    }

    const ES: Record<string, string> = {
      panel: 'Explorador',
      'new.tab': 'Nueva pestaña',
      'close.tab': 'Cerrar pestaña',
      back: 'Atrás',
      forward: 'Adelante',
      up: 'Subir un nivel',
      'path.placeholder': 'C:\\Users\\<username>\\Documents',
      new: 'Nuevo',
      'new.folder': 'Carpeta',
      'new.txt': 'Documento de texto (.txt)',
      'new.md': 'Markdown (.md)',
      'new.html': 'Página HTML (.html)',
      'new.bat': 'Script (.bat)',
      cut: 'Cortar',
      copy: 'Copiar',
      paste: 'Pegar',
      rename: 'Renombrar',
      delete: 'Eliminar',
      attach: 'Adjuntar / Subir',
      sort: 'Ordenar',
      'sort.name': 'Nombre',
      'sort.date': 'Fecha',
      'sort.type': 'Tipo',
      'sort.size': 'Tamaño',
      'view.details': 'Detalles',
      'view.icons': 'Iconos grandes',
      props: 'Propiedades',
      'cmd.hide': 'Ocultar barra de comandos',
      'cmd.show': 'Mostrar barra de comandos',
      pinned: 'Ancladas',
      quick: 'Acceso rápido',
      thispc: 'Este equipo',
      'quick.workspace': 'Workspace DSH',
      'quick.desktop': 'Escritorio',
      'quick.downloads': 'Descargas',
      'quick.documents': 'Documentos',
      'quick.pictures': 'Imágenes',
      pin: 'Anclar de Acceso rápido',
      unpin: 'Desanclar de Acceso rápido',
      'ctx.open': 'Abrir en nueva pestaña',
      'ctx.run': 'Ejecutar',
      'ctx.download': 'Descargar',
      'ctx.downloadZip': 'Descargar como .zip',
      'ctx.rar': 'Comprimir en .rar',
      'ctx.zip': 'Comprimir en .zip',
      'ctx.extractHere': 'Extraer aquí',
      'ctx.extractFolder': 'Extraer en carpeta',
      'confirm.delete': '¿Eliminar "{name}"? Esto no se puede deshacer.',
      'col.name': 'Nombre',
      'col.date': 'Fecha de modificación',
      'col.type': 'Tipo',
      'col.size': 'Tamaño',
      'empty.folder': 'Esta carpeta está vacía.',
      loading: 'Cargando…',
      retry: 'Reintentar',
      cancel: 'Cancelar',
      create: 'Crear',
      save: 'Guardar',
      saving: 'Guardando…',
      saved: 'Guardado',
      unsaved: 'Cambios sin guardar',
      run: 'Ejecutar',
      running: 'Ejecutando…',
      'exit.code': 'Código de salida',
      code: 'Código',
      plain: 'Vista plana',
      'office.title': '¿Cómo quieres abrir este documento?',
      'office.pdf': 'Vista exacta con Office (PDF)',
      'office.quick': 'Vista rápida en navegador',
      'office.converting': 'Convirtiendo con Office…',
      'image.download': 'Descargar',
      'image.zoomIn': 'Acercar',
      'image.zoomOut': 'Alejar',
      'image.reset': 'Restablecer zoom',
      'toast.uploaded': 'Subido',
      'toast.created': 'Creado',
      'toast.moved': 'Movido',
      'toast.copied': 'Copiado',
      'toast.pasted': 'Pegado',
      'toast.deleted': 'Eliminado',
      'toast.archived': 'Archivo creado',
      'toast.extracted': 'Extraído',
      'toast.pinned': 'Anclado',
      'toast.unpinned': 'Desanclado',
      'toast.renamed': 'Renombrado',
      'toast.runDone': 'Finalizado',
      'toast.copiedPath': 'Ruta copiada',
      'name.placeholder': 'Nombre',
      'folder.name.placeholder': 'Nombre de la carpeta',
      'error.network': 'No se pudo contactar con el servidor de Harness.',
      'error.http': 'La petición falló con estado',
      'error.auth': 'La sesión no está autenticada. Recarga esta página.',
      'error.denied': 'Permiso denegado para esa ruta.',
      'error.notFound': 'Ese archivo o carpeta no existe.',
      'error.alreadyExists': 'Ya existe un archivo o carpeta con ese nombre.',
      'error.invalidName': 'Usa un nombre simple: sin barras, sin «..» ni caracteres reservados.',
      'error.tooLarge': 'El archivo es demasiado grande para el editor.',
      'error.notText': 'Ese archivo no es texto UTF-8.',
      'error.generic': 'La operación falló.',
      'error.protected': 'Esa ubicación está protegida y no se puede eliminar.',
      'drop.hint': 'Suelta archivos para subirlos aquí',
      'sidebar.toggle': 'Mostrar u ocultar carpetas',
      'empty.tabs': 'No hay pestañas abiertas.',
      'open.folder': 'Abrir una carpeta',
      'no.preview': 'No hay vista previa disponible para este archivo.',
      'details.title': 'Propiedades',
      'details.path': 'Ruta',
      'details.size': 'Tamaño',
      'details.created': 'Creado',
      'details.modified': 'Modificado',
      'details.type': 'Tipo',
      'sheet': 'Hoja',
      'slide': 'Diapositiva',
      'run.console': 'Salida',
    }

    /** Panel-scoped styles; rendered as a React element so unmounting removes them. */
    const CSS = [
      '.wx{display:flex;flex-direction:column;flex:1;width:100%;height:100%;min-width:0;min-height:0;overflow:hidden;background:var(--dsw-alias-bg-base);color:var(--dsw-alias-label-primary);font-family:"Segoe UI Variable","Segoe UI",system-ui,sans-serif;font-size:14px;line-height:1.45;text-align:left}',
      '.wx *{box-sizing:border-box}',
      '.wx-btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;min-height:32px;padding:0 10px;border-radius:6px;border:1px solid transparent;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:13px;cursor:pointer;white-space:nowrap;user-select:none}',
      '.wx-btn:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-btn:focus-visible{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:1px}',
      '.wx-btn:disabled{opacity:.45;cursor:default}',
      '.wx-btn[data-active="true"]{background:var(--dsw-alias-interactive-bg-active)}',
      '.wx-btn-icon{min-width:32px;padding:0}',
      '.wx-tabs{display:flex;align-items:flex-end;gap:2px;padding:6px 8px 0;background:var(--dsw-alias-bg-layer-1);border-bottom:1px solid var(--dsw-alias-border-l1);overflow-x:auto;overflow-y:hidden;scrollbar-width:none}',
      '.wx-tabs::-webkit-scrollbar{display:none}',
      '.wx-tab{display:inline-flex;align-items:center;gap:8px;max-width:220px;min-height:36px;padding:0 8px 0 12px;border:1px solid transparent;border-bottom:none;border-radius:8px 8px 0 0;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;font-size:13px;cursor:pointer;white-space:nowrap}',
      '.wx-tab:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-tab[data-active="true"]{background:var(--dsw-alias-bg-base);color:var(--dsw-alias-label-primary);border-color:var(--dsw-alias-border-l1);box-shadow:inset 0 2px 0 var(--dsw-alias-brand-primary)}',
      '.wx-tab-name{overflow:hidden;text-overflow:ellipsis;min-width:0}',
      '.wx-tab-x{display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:4px;border:none;background:transparent;color:inherit;font-size:14px;cursor:pointer;flex:0 0 auto}',
      '.wx-tab-x:hover{background:var(--dsw-alias-interactive-bg-active)}',
      '.wx-nav{display:flex;align-items:center;gap:4px;padding:6px 8px;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base)}',
      '.wx-crumbs{display:flex;align-items:center;gap:2px;flex:1;min-width:0;overflow:hidden}',
      '.wx-crumb{max-width:200px;min-height:30px;padding:0 8px;border:none;border-radius:4px;background:transparent;color:var(--dsw-alias-label-secondary);font:inherit;font-size:13px;cursor:pointer;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
      '.wx-crumb:hover{background:var(--dsw-alias-interactive-bg-hover);color:var(--dsw-alias-label-primary)}',
      '.wx-path-input{flex:1;min-width:0;height:30px;padding:0 10px;border-radius:4px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font:inherit;font-size:13px}',
      '.wx-path-input:focus{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:-1px}',
      '.wx-cmd{display:flex;flex-wrap:wrap;align-items:center;gap:2px;padding:4px 8px;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}',
      '.wx-cmd-collapsed{display:flex;align-items:center;justify-content:flex-end;padding:2px 8px;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}',
      '.wx-sep{width:1px;align-self:stretch;margin:4px 6px;background:var(--dsw-alias-border-l1)}',
      '.wx-spacer{flex:1}',
      '.wx-body{display:flex;flex:1;min-height:0;min-width:0}',
      '.wx-side{flex:0 0 232px;width:232px;overflow-y:auto;padding:8px 6px 16px;border-right:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base)}',
      '.wx-side-head{display:flex;align-items:center;gap:6px;padding:8px 8px 4px;font-size:12px;font-weight:600;color:var(--dsw-alias-label-secondary);text-transform:uppercase;letter-spacing:.02em}',
      '.wx-side-row{display:flex;align-items:center;gap:8px;width:100%;min-height:34px;padding:4px 8px;border:none;border-radius:6px;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:13px;cursor:pointer;text-align:left}',
      '.wx-side-row:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-side-row[data-active="true"]{background:var(--dsw-alias-interactive-bg-active)}',
      '.wx-side-row-name{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1;min-width:0}',
      '.wx-side-tools{display:inline-flex;gap:2px;opacity:0}',
      '.wx-side-row:hover .wx-side-tools,.wx-side-row:focus-within .wx-side-tools{opacity:1}',
      '.wx-side-tool{display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;border:none;border-radius:4px;background:transparent;color:var(--dsw-alias-label-secondary);font-size:12px;cursor:pointer}',
      '.wx-side-tool:hover{background:var(--dsw-alias-interactive-bg-active);color:var(--dsw-alias-label-primary)}',
      '.wx-main{position:relative;display:flex;flex-direction:column;flex:1;min-width:0;min-height:0}',
      '.wx-list{flex:1;min-height:0;overflow:auto;padding:6px;-webkit-overflow-scrolling:touch}',
      '.wx-list[data-drag="true"]{outline:2px dashed var(--dsw-alias-brand-primary);outline-offset:-4px;background:color-mix(in srgb,var(--dsw-alias-brand-primary) 8%,transparent)}',
      '.wx-row{display:flex;align-items:center;gap:10px;width:100%;min-height:36px;padding:4px 10px;border:none;border-radius:6px;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:13px;cursor:pointer;text-align:left;user-select:none}',
      '.wx-row:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-row[data-selected="true"]{background:var(--dsw-alias-interactive-bg-active);outline:1px solid var(--dsw-alias-brand-primary)}',
      '.wx-row-icon{flex:0 0 auto;font-size:17px;width:22px;text-align:center}',
      '.wx-row-name{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
      '.wx-col{flex:0 0 auto;color:var(--dsw-alias-label-secondary);font-size:12px}',
      '.wx-col-name{flex:0 0 130px}.wx-col-date{flex:0 0 120px}.wx-col-type{flex:0 0 90px}.wx-col-size{flex:0 0 80px;text-align:right}',
      '.wx-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(96px,1fr));gap:4px;padding:6px}',
      '.wx-tile{display:flex;flex-direction:column;align-items:center;gap:6px;padding:10px 6px;border:none;border-radius:8px;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:12px;cursor:pointer;text-align:center;user-select:none}',
      '.wx-tile:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-tile[data-selected="true"]{background:var(--dsw-alias-interactive-bg-active);outline:1px solid var(--dsw-alias-brand-primary)}',
      '.wx-tile-icon{font-size:40px;line-height:1}',
      '.wx-tile-name{max-width:100%;overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;word-break:break-word}',
      '.wx-empty{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;flex:1;color:var(--dsw-alias-label-secondary);text-align:center;padding:24px}',
      '.wx-menu{position:fixed;z-index:60;min-width:230px;max-width:300px;max-height:70vh;overflow-y:auto;padding:5px;border-radius:8px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-overlay,var(--dsw-alias-bg-layer-1));box-shadow:0 8px 24px rgba(0,0,0,.28)}',
      '.wx-menu-item{display:flex;align-items:center;gap:10px;width:100%;min-height:34px;padding:4px 10px;border:none;border-radius:5px;background:transparent;color:var(--dsw-alias-label-primary);font:inherit;font-size:13px;cursor:pointer;text-align:left}',
      '.wx-menu-item:hover{background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-menu-item[data-danger="true"]{color:var(--dsw-alias-state-error-primary)}',
      '.wx-menu-sep{height:1px;margin:4px 6px;background:var(--dsw-alias-border-l1)}',
      '.wx-dropdown{position:absolute;z-index:50;min-width:220px;padding:5px;border-radius:8px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-overlay,var(--dsw-alias-bg-layer-1));box-shadow:0 8px 24px rgba(0,0,0,.28)}',
      '.wx-create{display:flex;flex-wrap:wrap;gap:8px;padding:8px;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}',
      '.wx-input{flex:1 1 160px;min-width:0;height:34px;padding:0 10px;border-radius:6px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font:inherit;font-size:14px}',
      '.wx-input:focus{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:-1px}',
      '.wx-btn-primary{background:var(--dsw-alias-brand-primary);color:var(--dsw-alias-bg-base);font-weight:600}',
      '.wx-btn-primary:hover{background:var(--dsw-alias-button-primary-hover,var(--dsw-alias-brand-primary));filter:brightness(1.06)}',
      '.wx-viewer{display:flex;flex-direction:column;flex:1;min-height:0;min-width:0}',
      '.wx-viewer-bar{display:flex;flex-wrap:wrap;align-items:center;gap:6px;padding:6px 10px;border-bottom:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}',
      '.wx-viewer-body{flex:1;min-height:0;overflow:auto;display:flex;align-items:center;justify-content:center;background:var(--dsw-alias-bg-layer-1)}',
      '.wx-checker{background-image:linear-gradient(45deg,#808080 25%,transparent 25%),linear-gradient(-45deg,#808080 25%,transparent 25%),linear-gradient(45deg,transparent 75%,#808080 75%),linear-gradient(-45deg,transparent 75%,#808080 75%);background-size:20px 20px;background-position:0 0,0 10px,10px -10px,-10px 0;background-color:#c0c0c0}',
      '.wx-img{max-width:100%;max-height:100%;object-fit:contain;transform-origin:center center}',
      '.wx-frame{width:100%;height:100%;border:none}',
      '.wx-video{max-width:100%;max-height:100%}',
      '.wx-textarea{flex:1;width:100%;min-height:0;margin:0;padding:12px;border:none;resize:none;background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;font-size:14px;line-height:1.55;tab-size:2;overflow:auto}',
      '.wx-textarea:focus{outline:2px solid var(--dsw-alias-brand-primary);outline-offset:-2px}',
      '.wx-plain{flex:1;width:100%;min-height:0;margin:0;padding:16px;overflow:auto;white-space:pre-wrap;word-break:break-word;font-size:14px;line-height:1.6}',
      '.wx-md{flex:1;width:100%;min-height:0;margin:0;padding:16px;overflow:auto;font-size:14px;line-height:1.6}',
      '.wx-md h1,.wx-md h2,.wx-md h3{margin:.8em 0 .4em}.wx-md p{margin:.4em 0}.wx-md code{background:var(--dsw-alias-interactive-bg-hover);padding:1px 5px;border-radius:4px;font-family:ui-monospace,Consolas,monospace}.wx-md pre{background:var(--dsw-alias-interactive-bg-hover);padding:10px;border-radius:6px;overflow:auto}.wx-md pre code{background:none;padding:0}.wx-md blockquote{border-left:3px solid var(--dsw-alias-border-l2);margin:.5em 0;padding:.2em 10px;color:var(--dsw-alias-label-secondary)}.wx-md a{color:var(--dsw-alias-brand-primary)}',
      '.wx-doc{flex:1;width:100%;min-height:0;margin:0;padding:20px;overflow:auto;background:#fff;color:#1a1a1a}',
      '.wx-table{border-collapse:collapse;font-size:13px}.wx-table td,.wx-table th{border:1px solid #d0d0d0;padding:4px 8px;max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
      '.wx-slide{width:min(680px,92%);margin:12px auto;padding:20px;border:1px solid var(--dsw-alias-border-l2);border-radius:8px;background:#fff;color:#1a1a1a;min-height:180px}',
      '.wx-console{flex:0 0 auto;max-height:34%;overflow:auto;margin:0;padding:10px 12px;border-top:1px solid var(--dsw-alias-border-l1);background:#1e1e1e;color:#d4d4d4;font-family:ui-monospace,Consolas,monospace;font-size:12.5px;white-space:pre-wrap;word-break:break-word}',
      '.wx-console-err{color:#f48771}',
      '.wx-symbols{display:flex;flex-wrap:wrap;gap:4px;padding:6px 8px;border-top:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-layer-1)}',
      '.wx-symbol{min-width:34px;min-height:34px;padding:0 6px;border-radius:6px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font-family:ui-monospace,Consolas,monospace;font-size:14px;cursor:pointer}',
      '.wx-office-choice{display:flex;flex-direction:column;gap:12px;align-items:center;justify-content:center;flex:1;padding:24px;text-align:center}',
      '.wx-office-card{display:flex;flex-direction:column;gap:6px;width:min(360px,90%);padding:18px;border-radius:10px;border:1px solid var(--dsw-alias-border-l2);background:var(--dsw-alias-bg-layer-1);color:var(--dsw-alias-label-primary);font:inherit;font-size:14px;cursor:pointer;text-align:left}',
      '.wx-office-card:hover{border-color:var(--dsw-alias-brand-primary);background:var(--dsw-alias-interactive-bg-hover)}',
      '.wx-office-card-sub{font-size:12.5px;color:var(--dsw-alias-label-secondary)}',
      '.wx-details{flex:0 0 250px;width:250px;overflow-y:auto;padding:12px;border-left:1px solid var(--dsw-alias-border-l1);background:var(--dsw-alias-bg-base)}',
      '.wx-details h4{margin:0 0 10px;font-size:13px}',
      '.wx-details-row{margin-bottom:10px}',
      '.wx-details-key{font-size:11.5px;color:var(--dsw-alias-label-secondary);text-transform:uppercase;letter-spacing:.02em}',
      '.wx-details-val{font-size:13px;word-break:break-word}',
      '.wx-toast{position:fixed;left:50%;bottom:calc(20px + env(safe-area-inset-bottom,0px));z-index:80;max-width:calc(100vw - 32px);padding:9px 16px;border:1px solid var(--dsw-alias-border-l2);border-radius:999px;background:var(--dsw-alias-bg-overlay,var(--dsw-alias-bg-layer-1));color:var(--dsw-alias-label-primary);font-size:13px;transform:translateX(-50%);box-shadow:0 4px 16px rgba(0,0,0,.25)}',
      '.wx-toast[data-tone="error"]{border-color:var(--dsw-alias-state-error-primary);color:var(--dsw-alias-state-error-primary)}',
      '.wx-toast[data-tone="success"]{border-color:var(--dsw-alias-state-success-primary, var(--dsw-alias-brand-primary))}',
      '.wx-note{padding:8px 12px;font-size:13px;color:var(--dsw-alias-state-error-primary)}',
      '.wx-badge{display:inline-flex;align-items:center;gap:4px;padding:1px 8px;border-radius:999px;background:var(--dsw-alias-interactive-bg-hover);font-size:11.5px;color:var(--dsw-alias-label-secondary)}',
      '@media (max-width:860px){',
      '.wx-side{position:absolute;z-index:40;top:0;left:0;bottom:0;width:260px;flex-basis:260px;transform:translateX(-100%);transition:transform .18s ease;box-shadow:4px 0 18px rgba(0,0,0,.3)}',
      '.wx[data-sidebar="open"] .wx-side{transform:translateX(0)}',
      '.wx-btn{min-height:40px}',
      '.wx-btn-icon{min-width:40px}',
      '.wx-row{min-height:44px}',
      '.wx-path-input,.wx-input{height:40px;font-size:16px}',
      '.wx-crumb{min-height:40px}',
      '.wx-textarea{font-size:16px}',
      '}',
    ].join('\n')

    // ---------------------------------------------------------------- helpers

    /** Base name of a resolved path. */
    function baseName(path: string): string {
      const trimmed = String(path).replace(/[\\/]+$/, '')
      const parts = trimmed.split(/[\\/]/)
      return parts[parts.length - 1] || trimmed
    }

    /** Extension (lowercase, no dot) of a path. */
    function extOf(path: string): string {
      const base = baseName(path)
      const dot = base.lastIndexOf('.')
      return dot > 0 ? base.slice(dot + 1).toLowerCase() : ''
    }

    /** Parent directory, or null at a filesystem root. */
    function parentOf(path: string): string | null {
      const trimmed = String(path).replace(/[\\/]+$/, '')
      const idx = Math.max(trimmed.lastIndexOf('\\'), trimmed.lastIndexOf('/'))
      if (idx <= 0) return /^[A-Za-z]:$/.test(trimmed) ? null : (trimmed.includes(':') ? null : null)
      const parent = trimmed.slice(0, idx)
      return parent === '' || parent === trimmed ? null : parent + '\\'
    }

    /** Human size of one entry. */
    function formatBytes(size: number): string {
      if (typeof size !== 'number' || !Number.isFinite(size) || size < 0) return ''
      if (size < 1024) return size + ' B'
      const units = ['KB', 'MB', 'GB']
      let value = size / 1024
      let index = 0
      while (value >= 1024 && index < units.length - 1) { value /= 1024; index += 1 }
      return (value < 10 ? value.toFixed(1) : String(Math.round(value))) + ' ' + units[index]
    }

    /** Short local date of one entry. */
    function formatDate(iso: string): string {
      const date = new Date(iso)
      if (Number.isNaN(date.getTime())) return ''
      return date.toLocaleString(undefined, { month: 'short', day: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit' })
    }

    /** Navigable prefixes of one absolute path (drive + segments). */
    function breadcrumbsOf(path: string): Array<{ label: string; path: string }> {
      const text = String(path)
      const parts = text.replace(/[\\/]+/g, '/').split('/').filter((s) => s !== '')
      if (parts.length === 0) return [{ label: text, path: text }]
      const crumbs: Array<{ label: string; path: string }> = []
      if (/^[A-Za-z]:$/.test(parts[0])) {
        crumbs.push({ label: parts[0] + '\\', path: parts[0] + '\\' })
        let accumulated = parts[0]
        for (let i = 1; i < parts.length; i += 1) {
          accumulated += '\\' + parts[i]
          crumbs.push({ label: parts[i], path: accumulated })
        }
        return crumbs
      }
      const unc = /^[\\/]{2}/.test(text)
      crumbs.push({ label: unc ? '\\\\' + parts[0] : '/' + parts[0], path: unc ? '\\\\' + parts[0] : '/' + parts[0] })
      let accumulated = unc ? '\\\\' + parts[0] : '/' + parts[0]
      for (let i = 1; i < parts.length; i += 1) {
        accumulated += '\\' + parts[i]
        crumbs.push({ label: parts[i], path: accumulated })
      }
      return crumbs
    }

    /** True for a plain entry name: no separators, no reserved names. */
    function validName(name: string): boolean {
      if (name === '' || name === '.' || name === '..') return false
      if (/[/\\:*?"<>|]/.test(name)) return false
      if (/[. ]$/.test(name)) return false
      return !/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\..*)?$/i.test(name)
    }

    const IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'webp', 'gif', 'svg', 'bmp', 'ico'])
    const VIDEO_EXTS = new Set(['mp4', 'webm', 'mov'])
    const OFFICE_EXTS = new Set(['docx', 'xlsx', 'pptx'])
    const ARCHIVE_EXTS = new Set(['zip', 'rar', '7z'])
    const SCRIPT_EXTS = new Set(['bat', 'cmd'])
    const TEXT_EXTS = new Set(['txt', 'md', 'html', 'htm', 'json', 'bat', 'cmd', 'js', 'ts', 'tsx', 'jsx', 'css', 'xml', 'yml', 'yaml', 'csv', 'log', 'ini', 'env', 'py', 'sh', 'ps1', 'sql', 'toml'])

    /** An emoji glyph for one entry, by type/extension. */
    function glyphOf(entry: { type: string; ext?: string; name?: string }): string {
      if (entry.type === 'dir') return '📁'
      const ext = (entry.ext || extOf(entry.name || '')).toLowerCase()
      if (IMAGE_EXTS.has(ext)) return '🖼️'
      if (ext === 'pdf') return '📕'
      if (VIDEO_EXTS.has(ext)) return '🎬'
      if (OFFICE_EXTS.has(ext)) return ext === 'xlsx' ? '📗' : ext === 'pptx' ? '📙' : '📘'
      if (ARCHIVE_EXTS.has(ext)) return '🗜️'
      if (SCRIPT_EXTS.has(ext)) return '⚙️'
      if (ext === 'md') return '📝'
      if (TEXT_EXTS.has(ext)) return '📄'
      return '📄'
    }

    /** A small UI glyph (arrow, plus, etc.) as text. */
    function uiGlyph(kind: string): string {
      const map: Record<string, string> = {
        back: '←', forward: '→', up: '↑', close: '×', plus: '+',
        collapse: '⌃', expand: '⌄', scissors: '✂', copy: '⧉', paste: '📋',
        rename: '✎', trash: '🗑', attach: '📎', sort: '⇅', details: 'ℹ',
        run: '▶', save: '💾', pin: '📌', unpin: '📍', drive: '💽',
        home: '🏠', desktop: '🖥', download: '⬇', folder: '📁', menu: '☰',
      }
      return map[kind] || '•'
    }

    // ---------------------------------------------------------------- API client

    /** JSON request that maps the Host's `{ok:false}` envelope to a rejected promise. */
    async function apiJson(url: string, init?: RequestInit, t?: (k: string) => string): Promise<any> {
      let response: Response
      try {
        response = await fetch(url, Object.assign({ credentials: 'same-origin', headers: { accept: 'application/json' } }, init))
      } catch (error) {
        throw Object.assign(new Error(t ? t('error.network') : 'network'), { status: 0 })
      }
      const text = await response.text()
      let body: any = null
      try { body = text === '' ? null : JSON.parse(text) } catch (error) { body = null }
      if (!response.ok || (body !== null && body.ok === false)) {
        const reason = body !== null && typeof body.error === 'string' ? body.error : 'Request failed with status ' + response.status
        throw Object.assign(new Error(reason), { status: response.status, code: body?.code || '' })
      }
      return body
    }

    function postJson(url: string, payload: unknown): Promise<any> {
      return apiJson(url, { method: 'POST', headers: { accept: 'application/json', 'content-type': 'application/json' }, body: JSON.stringify(payload) })
    }

    /** Short localized reading of a Host failure. */
    function describeError(error: any, t: (k: string) => string): string {
      const status = error?.status
      if (status === 401) return t('error.auth')
      if (status === 403) return error?.code === 'protected-path' ? t('error.protected') : t('error.denied')
      if (status === 404) return t('error.notFound')
      if (status === 409) return t('error.alreadyExists')
      if (status === 413) return t('error.tooLarge')
      if (status === 415) return t('error.notText')
      const message = typeof error?.message === 'string' ? error.message : ''
      return message === '' ? t('error.generic') : message
    }

    // ---------------------------------------------------------------- icons

    /** Left-rail glyph: a Windows-style amber folder. */
    function PanelIcon(props: any) {
      const size = typeof props?.size === 'number' ? props.size : 18
      return h('svg', { width: size, height: size, viewBox: '0 0 24 24', 'aria-hidden': 'true' },
        h('path', { d: 'M3 7a2 2 0 0 1 2-2h4.2a2 2 0 0 1 1.4.6L12 7h7a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z', fill: '#F5A623' }),
        h('path', { d: 'M3 9.5h18V18a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z', fill: '#FFC848' }))
    }

    // ---------------------------------------------------------------- root page

    interface Tab {
      id: string
      kind: 'folder' | 'file'
      title: string
      path?: string
      filePath?: string
      history?: string[]
      histIndex?: number
    }

    let tabSeq = 0
    function nextTabId(): string { tabSeq += 1; return 'tab-' + tabSeq + '-' + Date.now() }

    function ExplorerPage(props: any) {
      const t: (k: string) => string = props.t
      const [rootInfo, setRootInfo] = useState<any>(null)
      const [tabs, setTabs] = useState<Tab[]>([])
      const [activeId, setActiveId] = useState<string | null>(null)
      const [pinned, setPinned] = useState<string[]>(() => {
        try { const raw = window.localStorage.getItem(LS_PINS); const v = raw ? JSON.parse(raw) : []; return Array.isArray(v) ? v.filter((x: any) => typeof x === 'string') : [] } catch (error) { return [] }
      })
      const [toast, setToast] = useState<{ tone: string; text: string } | null>(null)
      const [sidebarOpen, setSidebarOpen] = useState(false)
      const [commandBarOpen, setCommandBarOpen] = useState<boolean>(() => {
        try { return window.localStorage.getItem(LS_CMD) !== '0' } catch (error) { return true }
      })
      const [viewMode, setViewMode] = useState<'details' | 'icons'>(() => {
        try { return window.localStorage.getItem(LS_VIEW) === 'icons' ? 'icons' : 'details' } catch (error) { return 'details' }
      })
      const [clipboard, setClipboard] = useState<{ mode: 'copy' | 'cut'; paths: string[] } | null>(null)
      const [rootFailed, setRootFailed] = useState(false)

      const showToast = (text: string, tone = 'info') => setToast({ tone, text })
      const notify = (key: string, tone = 'success') => showToast(t(key), tone)

      // Persist pins / view / command bar.
      useEffect(() => { try { window.localStorage.setItem(LS_PINS, JSON.stringify(pinned)) } catch (error) {} }, [pinned])
      useEffect(() => { try { window.localStorage.setItem(LS_VIEW, viewMode) } catch (error) {} }, [viewMode])
      useEffect(() => { try { window.localStorage.setItem(LS_CMD, commandBarOpen ? '1' : '0') } catch (error) {} }, [commandBarOpen])

      // Toast auto-dismiss.
      useEffect(() => {
        if (toast === null) return undefined
        const timer = window.setTimeout(() => setToast(null), toast.tone === 'error' ? 6000 : 2600)
        return () => window.clearTimeout(timer)
      }, [toast])

      // Fetch root info once.
      useEffect(() => {
        let alive = true
        apiJson(API + '/root', undefined, t).then((data) => {
          if (!alive) return
          setRootInfo(data)
          setRootFailed(false)
          setTabs((current) => {
            if (current.length > 0) return current
            const first: Tab = { id: nextTabId(), kind: 'folder', title: baseName(data.root), path: data.root, history: [data.root], histIndex: 0 }
            setActiveId(first.id)
            return [first]
          })
        }).catch((error) => {
          if (!alive) return
          setRootFailed(true)
          showToast(describeError(error, t), 'error')
        })
        return () => { alive = false }
      }, [])

      const activeTab = tabs.find((tab) => tab.id === activeId) || null

      const openFolderTab = (path: string) => {
        const id = nextTabId()
        setTabs((current) => [...current, { id, kind: 'folder', title: baseName(path) || path, path, history: [path], histIndex: 0 }])
        setActiveId(id)
        setSidebarOpen(false)
      }

      const openFileTab = (filePath: string) => {
        const existing = tabs.find((tab) => tab.kind === 'file' && tab.filePath === filePath)
        if (existing !== undefined) { setActiveId(existing.id); return }
        const id = nextTabId()
        setTabs((current) => [...current, { id, kind: 'file', title: baseName(filePath), filePath }])
        setActiveId(id)
      }

      const closeTab = (id: string) => {
        setTabs((current) => {
          const index = current.findIndex((tab) => tab.id === id)
          if (index < 0) return current
          const next = current.filter((tab) => tab.id !== id)
          setActiveId((active) => {
            if (active !== id) return active
            if (next.length === 0) return null
            return next[Math.min(index, next.length - 1)].id
          })
          return next
        })
      }

      const updateTab = (id: string, patch: Partial<Tab>) => {
        setTabs((current) => current.map((tab) => (tab.id === id ? Object.assign({}, tab, patch) : tab)))
      }

      const togglePin = (path: string) => {
        setPinned((current) => {
          if (current.includes(path)) { notify('toast.unpinned'); return current.filter((p) => p !== path) }
          notify('toast.pinned')
          return [...current, path]
        })
      }

      const movePin = (path: string, delta: number) => {
        setPinned((current) => {
          const index = current.indexOf(path)
          const target = index + delta
          if (index < 0 || target < 0 || target >= current.length) return current
          const next = [...current]
          const tmp = next[index]; next[index] = next[target]; next[target] = tmp
          return next
        })
      }

      // Internal clipboard actions (cut/copy) operate on the active folder tab.
      const doCut = (paths: string[]) => { setClipboard({ mode: 'cut', paths }); showToast(t('cut') + ': ' + paths.length) }
      const doCopy = (paths: string[]) => { setClipboard({ mode: 'copy', paths }); showToast(t('copy') + ': ' + paths.length) }

      const pasteInto = async (folderPath: string) => {
        if (clipboard === null || clipboard.paths.length === 0) {
          // No internal clipboard: try the OS clipboard for files.
          await pasteFilesFromClipboard(folderPath)
          return
        }
        let ok = 0
        for (const source of clipboard.paths) {
          const target = joinInto(folderPath, baseName(source))
          try {
            if (clipboard.mode === 'cut') await postJson(API + '/move', { from: source, to: target })
            else await postJson(API + '/copy', { from: source, to: target })
            ok += 1
          } catch (error) { showToast(describeError(error, t), 'error') }
        }
        if (ok > 0) {
          if (clipboard.mode === 'cut') setClipboard(null)
          showToast(t(clipboard.mode === 'cut' ? 'toast.moved' : 'toast.copied'))
          setReloadTick((v) => v + 1)
        }
      }

      const pasteFilesFromClipboard = async (folderPath: string) => {
        try {
          if (!navigator.clipboard || typeof navigator.clipboard.read !== 'function') {
            showToast(t('error.generic'), 'error')
            return
          }
          const items = await navigator.clipboard.read()
          const files: File[] = []
          for (const item of items) {
            for (const type of item.types) {
              if (type.startsWith('image/') || type.startsWith('file/')) {
                const blob = await item.getType(type)
                files.push(new File([blob], 'pegado-' + Date.now() + '.' + (type.split('/')[1] || 'bin'), { type }))
              }
            }
          }
          if (files.length === 0) { showToast(t('error.generic'), 'error'); return }
          await uploadFiles(files, folderPath)
        } catch (error) {
          showToast(t('error.generic') + ' (Ctrl+V)', 'error')
        }
      }

      const uploadFiles = async (files: File[], folderPath: string) => {
        let ok = 0
        for (const file of files) {
          try {
            await fetch(API + '/upload?dir=' + encodeURIComponent(folderPath) + '&name=' + encodeURIComponent(file.name), {
              method: 'POST', credentials: 'same-origin', body: file,
            }).then((r) => { if (!r.ok) throw new Error('upload ' + r.status) })
            ok += 1
          } catch (error) { showToast(describeError(error, t), 'error') }
        }
        if (ok > 0) { notify('toast.uploaded'); setReloadTick((v) => v + 1) }
      }

      const [reloadTick, setReloadTick] = useState(0)

      // Global paste + Ctrl+V while mounted.
      useEffect(() => {
        const onPaste = (event: ClipboardEvent) => {
          const tab = activeTab
          if (tab === null || tab.kind !== 'folder' || typeof tab.path !== 'string') return
          const files = event.clipboardData?.files
          if (files && files.length > 0) {
            event.preventDefault()
            uploadFiles(Array.from(files), tab.path)
          }
        }
        document.addEventListener('paste', onPaste)
        return () => document.removeEventListener('paste', onPaste)
      }, [activeTab, clipboard])

      if (rootInfo === null) {
        return h('div', { className: 'wx' },
          h('style', { dangerouslySetInnerHTML: { __html: CSS } }),
          h('div', { className: 'wx-empty' },
            rootFailed
              ? h(Fragment, null,
                  h('p', null, t('error.network')),
                  h('button', { type: 'button', className: 'wx-btn wx-btn-primary', onClick: () => window.location.reload() }, t('retry')))
              : h('p', { role: 'status' }, t('loading'))))
      }

      return h('div', { className: 'wx', 'data-sidebar': sidebarOpen ? 'open' : 'closed' },
        h('style', { dangerouslySetInnerHTML: { __html: CSS } }),
        // Tab bar
        h('div', { className: 'wx-tabs', role: 'tablist' },
          tabs.map((tab) => h('div', {
            key: tab.id, className: 'wx-tab', 'data-active': tab.id === activeId ? 'true' : 'false',
            role: 'tab', 'aria-selected': tab.id === activeId ? 'true' : 'false',
            onClick: () => setActiveId(tab.id), title: tab.title,
          },
          h('span', { 'aria-hidden': 'true' }, tab.kind === 'folder' ? '📁' : glyphOf({ type: 'file', name: tab.title })),
          h('span', { className: 'wx-tab-name' }, tab.title),
          h('button', {
            type: 'button', className: 'wx-tab-x', 'aria-label': t('close.tab'), title: t('close.tab'),
            onClick: (event: any) => { event.stopPropagation(); closeTab(tab.id) },
          }, uiGlyph('close')))),
          h('button', {
            type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('new.tab'), title: t('new.tab'),
            onClick: () => openFolderTab(rootInfo.root),
          }, uiGlyph('plus'))),
        // Body
        tabs.length === 0
          ? h('div', { className: 'wx-empty' },
              h('p', null, t('empty.tabs')),
              h('button', { type: 'button', className: 'wx-btn wx-btn-primary', onClick: () => openFolderTab(rootInfo.root) }, t('open.folder')))
          : h('div', { className: 'wx-body' },
              activeTab !== null && activeTab.kind === 'folder'
                ? h(FolderView, {
                    key: activeTab.id,
                    t, tab: activeTab, rootInfo, pinned, clipboard, viewMode, setViewMode,
                    commandBarOpen, setCommandBarOpen, sidebarOpen, setSidebarOpen,
                    onNavigate: (path: string) => {
                      const history = (activeTab.history || []).slice(0, (activeTab.histIndex ?? 0) + 1)
                      history.push(path)
                      updateTab(activeTab.id, { path, title: baseName(path) || path, history, histIndex: history.length - 1 })
                    },
                    onBack: () => {
                      const history = activeTab.history || []
                      const idx = activeTab.histIndex ?? 0
                      if (idx > 0) updateTab(activeTab.id, { histIndex: idx - 1, path: history[idx - 1], title: baseName(history[idx - 1]) })
                    },
                    onForward: () => {
                      const history = activeTab.history || []
                      const idx = activeTab.histIndex ?? 0
                      if (idx < history.length - 1) updateTab(activeTab.id, { histIndex: idx + 1, path: history[idx + 1], title: baseName(history[idx + 1]) })
                    },
                    onOpenFile: openFileTab,
                    onTogglePin: togglePin,
                    onMovePin: movePin,
                    onCut: doCut, onCopy: doCopy, onPaste: pasteInto,
                    onUpload: (files: File[]) => uploadFiles(files, activeTab.path || rootInfo.root),
                    onOpenFolderTab: openFolderTab,
                    showToast, notify,
                    reloadTick,
                    onRefresh: () => setReloadTick((v) => v + 1),
                  })
                : activeTab !== null && activeTab.kind === 'file'
                  ? h(FileViewer, { key: activeTab.id, t, tab: activeTab, rootInfo, showToast, notify })
                  : h('div', { className: 'wx-empty' }, h('p', null, t('loading'))),
              // Quick-access sidebar (shared across folder tabs)
              activeTab !== null && activeTab.kind === 'folder'
                ? h(SideBar, {
                    t, rootInfo, pinned, activePath: activeTab.path || '',
                    onNavigate: (path: string) => {
                      const history = (activeTab.history || []).slice(0, (activeTab.histIndex ?? 0) + 1)
                      history.push(path)
                      updateTab(activeTab.id, { path, title: baseName(path) || path, history, histIndex: history.length - 1 })
                      setSidebarOpen(false)
                    },
                    onTogglePin: togglePin, onMovePin: movePin,
                  })
                : null),
        toast !== null ? h('div', { className: 'wx-toast', 'data-tone': toast.tone, role: toast.tone === 'error' ? 'alert' : 'status' }, toast.text) : null)
    }

    /** Join a child name onto a folder path. */
    function joinInto(directory: string, name: string): string {
      if (directory.endsWith('\\') || directory.endsWith('/')) return directory + name
      return directory + '\\' + name
    }

    // ---------------------------------------------------------------- sidebar

    function SideBar(props: any) {
      const { t, rootInfo, pinned, activePath, onNavigate, onTogglePin, onMovePin } = props
      const quick = [
        { key: 'quick.workspace', path: rootInfo.root, glyph: '🏠' },
        { key: 'quick.desktop', path: rootInfo.userFolders.desktop, glyph: '🖥' },
        { key: 'quick.downloads', path: rootInfo.userFolders.downloads, glyph: '⬇' },
        { key: 'quick.documents', path: rootInfo.userFolders.documents, glyph: '📄' },
        { key: 'quick.pictures', path: rootInfo.userFolders.pictures, glyph: '🖼' },
      ]
      const row = (path: string, label: string, glyph: string, key?: string) => h('button', {
        type: 'button', className: 'wx-side-row', 'data-active': path === activePath ? 'true' : 'false',
        onClick: () => onNavigate(path), title: path,
      },
      h('span', { 'aria-hidden': 'true' }, glyph),
      h('span', { className: 'wx-side-row-name' }, label),
      key ? h('span', { className: 'wx-side-tools' },
        h('button', { type: 'button', className: 'wx-side-tool', 'aria-label': t('unpin'), title: t('unpin'), onClick: (e: any) => { e.stopPropagation(); onTogglePin(path) } }, uiGlyph('unpin'))) : null)

      return h('div', { className: 'wx-side', 'aria-label': t('quick') },
        pinned.length > 0 ? h(Fragment, null,
          h('div', { className: 'wx-side-head' }, uiGlyph('pin'), ' ', t('pinned')),
          pinned.map((path: string, index: number) => h('div', { key: path, className: 'wx-side-row-wrap', style: { display: 'flex', alignItems: 'center' } },
            row(path, baseName(path) || path, '📌'),
            h('span', { className: 'wx-side-tools', style: { opacity: 1 } },
              h('button', { type: 'button', className: 'wx-side-tool', 'aria-label': 'up', disabled: index === 0, onClick: () => onMovePin(path, -1) }, '↑'),
              h('button', { type: 'button', className: 'wx-side-tool', 'aria-label': 'down', disabled: index === pinned.length - 1, onClick: () => onMovePin(path, 1) }, '↓'))))) : null,
        h('div', { className: 'wx-side-head' }, uiGlyph('home'), ' ', t('quick')),
        quick.map((item) => row(item.path, t(item.key), item.glyph)),
        h('div', { className: 'wx-side-head' }, uiGlyph('drive'), ' ', t('thispc')),
        (rootInfo.drives || []).map((drive: any) => row(drive.path, (drive.label ? drive.label + ' (' + drive.path + ')' : drive.path), '💽'))
      )
    }

    // ---------------------------------------------------------------- folder view

    function FolderView(props: any) {
      const {
        t, tab, rootInfo, pinned, clipboard, viewMode, setViewMode,
        commandBarOpen, setCommandBarOpen, sidebarOpen, setSidebarOpen,
        onNavigate, onBack, onForward, onOpenFile, onTogglePin, onMovePin,
        onCut, onCopy, onPaste, onUpload, onOpenFolderTab, showToast, notify, reloadTick,
      } = props
      const folderPath: string = tab.path || rootInfo.root
      const [entries, setEntries] = useState<any[]>([])
      const [loading, setLoading] = useState(true)
      const [error, setError] = useState<any>(null)
      const [sortKey, setSortKey] = useState<'name' | 'date' | 'type' | 'size'>('name')
      const [sortDir, setSortDir] = useState<1 | -1>(1)
      const [selection, setSelection] = useState<Set<string>>(new Set())
      const [menu, setMenu] = useState<{ x: number; y: number; entry: any } | null>(null)
      const [create, setCreate] = useState<{ kind: string; ext: string; name: string } | null>(null)
      const [renaming, setRenaming] = useState<string | null>(null)
      const [renameValue, setRenameValue] = useState('')
      const [showDetails, setShowDetails] = useState(false)
      const [details, setDetails] = useState<any>(null)
      const [dragOver, setDragOver] = useState(false)
      const [pathEditing, setPathEditing] = useState(false)
      const [pathDraft, setPathDraft] = useState(folderPath)
      const [newMenuOpen, setNewMenuOpen] = useState(false)
      const [sortMenuOpen, setSortMenuOpen] = useState(false)
      const listRef = useRef<HTMLDivElement | null>(null)
      const createInputRef = useRef<HTMLInputElement | null>(null)
      const longPressRef = useRef<number | null>(null)
      const touchStartRef = useRef<{ x: number; y: number } | null>(null)

      // Load the listing.
      useEffect(() => {
        let cancelled = false
        setLoading(true)
        setError(null)
        apiJson(API + '/list?path=' + encodeURIComponent(folderPath), undefined, t).then((data) => {
          if (cancelled) return
          setEntries(Array.isArray(data.entries) ? data.entries : [])
          setLoading(false)
        }).catch((err) => {
          if (cancelled) return
          setError(err)
          setLoading(false)
        })
        return () => { cancelled = true }
      }, [folderPath, reloadTick])

      // Reset selection / menus when the folder changes.
      useEffect(() => { setSelection(new Set()); setMenu(null); setCreate(null); setRenaming(null); setPathDraft(folderPath) }, [folderPath])

      // Close popovers on outside click / Esc.
      useEffect(() => {
        const onDown = (event: MouseEvent) => {
          const target = event.target as HTMLElement
          if (!target.closest('.wx-menu') && !target.closest('.wx-dropdown')) setMenu(null)
          if (!target.closest('.wx-dropdown') && !target.closest('[data-newmenu]')) setNewMenuOpen(false)
          if (!target.closest('.wx-dropdown') && !target.closest('[data-sortmenu]')) setSortMenuOpen(false)
        }
        const onKey = (event: KeyboardEvent) => { if (event.key === 'Escape') { setMenu(null); setNewMenuOpen(false); setSortMenuOpen(false); setCreate(null); setRenaming(null) } }
        document.addEventListener('mousedown', onDown)
        document.addEventListener('keydown', onKey)
        return () => { document.removeEventListener('mousedown', onDown); document.removeEventListener('keydown', onKey) }
      }, [])

      // Fetch properties for a single selection.
      useEffect(() => {
        if (selection.size !== 1 || !showDetails) { setDetails(null); return undefined }
        const path = Array.from(selection)[0]
        let alive = true
        apiJson(API + '/stat?path=' + encodeURIComponent(path), undefined, t).then((data) => { if (alive) setDetails(data) }).catch(() => { if (alive) setDetails(null) })
        return () => { alive = false }
      }, [selection, showDetails])

      const sorted = useMemo(() => {
        const list = [...entries]
        list.sort((a, b) => {
          if ((a.type === 'dir') !== (b.type === 'dir')) return a.type === 'dir' ? -1 : 1
          let cmp = 0
          if (sortKey === 'name') cmp = a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' })
          else if (sortKey === 'date') cmp = new Date(a.mtime).getTime() - new Date(b.mtime).getTime()
          else if (sortKey === 'size') cmp = (a.size || 0) - (b.size || 0)
          else if (sortKey === 'type') cmp = (a.ext || '').localeCompare(b.ext || '') || a.name.localeCompare(b.name)
          return cmp * sortDir
        })
        return list
      }, [entries, sortKey, sortDir])

      const activate = (entry: any) => {
        if (entry.type === 'dir') onNavigate(entry.path)
        else onOpenFile(entry.path)
      }

      const handleRowClick = (event: any, entry: any) => {
        if (event.ctrlKey || event.metaKey) {
          setSelection((current) => { const next = new Set(current); if (next.has(entry.path)) next.delete(entry.path); else next.add(entry.path); return next })
        } else {
          setSelection(new Set([entry.path]))
        }
      }

      const openMenu = (x: number, y: number, entry: any) => {
        if (!selection.has(entry.path)) setSelection(new Set([entry.path]))
        setMenu({ x, y, entry })
      }

      const startLongPress = (event: any, entry: any) => {
        const touch = event.touches?.[0]
        if (!touch) return
        touchStartRef.current = { x: touch.clientX, y: touch.clientY }
        longPressRef.current = window.setTimeout(() => { openMenu(touch.clientX, touch.clientY, entry) }, 500)
      }
      const cancelLongPress = (event: any) => {
        if (longPressRef.current !== null) { window.clearTimeout(longPressRef.current); longPressRef.current = null }
        const touch = event.touches?.[0]
        if (touch && touchStartRef.current) {
          const dx = Math.abs(touch.clientX - touchStartRef.current.x)
          const dy = Math.abs(touch.clientY - touchStartRef.current.y)
          if (dx > 10 || dy > 10) { longPressRef.current = null }
        }
      }

      // Actions --------------------------------------------------------------
      const doDelete = async (entry: any) => {
        const message = t('confirm.delete').replace('{name}', entry.name)
        if (!window.confirm(message)) return
        try {
          await postJson(API + '/delete', { path: entry.path })
          notify('toast.deleted')
          setSelection(new Set())
          setReloadTick2()
        } catch (error) { showToast(describeError(error, t), 'error') }
      }
      const setReloadTick2 = () => { props.onRefresh ? props.onRefresh() : undefined }

      const doRename = async () => {
        if (renaming === null) return
        const name = renameValue.trim()
        if (!validName(name)) { showToast(t('error.invalidName'), 'error'); return }
        const parent = parentOf(renaming) || ''
        const target = joinInto(parent, name)
        try {
          await postJson(API + '/move', { from: renaming, to: target })
          notify('toast.renamed')
          setRenaming(null)
          setReloadTick2()
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const doArchive = async (format: 'rar' | 'zip') => {
        const paths = Array.from(selection)
        if (paths.length === 0) return
        try {
          await postJson(API + '/archive', { paths, format })
          notify('toast.archived')
          setReloadTick2()
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const doExtract = async (intoFolder: boolean) => {
        const entry = menu?.entry
        if (!entry) return
        try {
          const payload: any = { archive: entry.path }
          if (intoFolder) payload.dest = joinInto(folderPath, baseName(entry.path).replace(/\.[^.]+$/, ''))
          await postJson(API + '/extract', payload)
          notify('toast.extracted')
          setReloadTick2()
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const downloadOne = (entry: any) => {
        const a = document.createElement('a')
        a.href = API + '/download?path=' + encodeURIComponent(entry.path)
        a.download = entry.name
        document.body.appendChild(a)
        a.click()
        a.remove()
      }

      const downloadZip = async (paths: string[]) => {
        try {
          const response = await fetch(API + '/download-zip', {
            method: 'POST', credentials: 'same-origin',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ paths }),
          })
          if (!response.ok) throw new Error('zip ' + response.status)
          const blob = await response.blob()
          const url = URL.createObjectURL(blob)
          const a = document.createElement('a')
          a.href = url
          a.download = 'descarga.zip'
          document.body.appendChild(a)
          a.click()
          a.remove()
          window.setTimeout(() => URL.revokeObjectURL(url), 4000)
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const runScript = async (entry: any) => {
        try {
          const result = await postJson(API + '/run', { path: entry.path, timeoutMs: 60000 })
          onOpenFile(entry.path)
          notify('toast.runDone')
          void result
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const createEntry = async () => {
        if (create === null) return
        const name = create.name.trim()
        if (!validName(name)) { showToast(t('error.invalidName'), 'error'); return }
        const full = name.includes('.') ? name : name + create.ext
        const target = joinInto(folderPath, full)
        try {
          if (create.kind === 'dir') {
            await postJson(API + '/mkdir', { path: target })
          } else {
            await postJson(API + '/write', { path: target, content: '', createOnly: true })
          }
          notify('toast.created')
          setCreate(null)
          setReloadTick2()
          if (create.kind !== 'dir') onOpenFile(target)
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      // Context menu items ---------------------------------------------------
      const menuItems = () => {
        const entry = menu?.entry
        if (!entry) return []
        const isDir = entry.type === 'dir'
        const ext = (entry.ext || extOf(entry.name)).toLowerCase()
        const items: any[] = []
        if (isDir) {
          items.push({ label: t('ctx.open'), glyph: '📁', action: () => onOpenFolderTab(entry.path) })
        } else {
          items.push({ label: t('ctx.open'), glyph: '📄', action: () => onOpenFile(entry.path) })
          if (SCRIPT_EXTS.has(ext)) items.push({ label: t('ctx.run'), glyph: '▶', action: () => runScript(entry) })
          items.push({ label: t('ctx.download'), glyph: '⬇', action: () => downloadOne(entry) })
        }
        if (selection.size > 1) {
          items.push({ label: t('ctx.downloadZip'), glyph: '🗜', action: () => downloadZip(Array.from(selection)) })
        }
        items.push({ sep: true })
        items.push({ label: t('cut'), glyph: '✂', action: () => onCut(Array.from(selection.size ? selection : [entry.path])) })
        items.push({ label: t('copy'), glyph: '⧉', action: () => onCopy(Array.from(selection.size ? selection : [entry.path])) })
        items.push({ label: t('paste'), glyph: '📋', action: () => onPaste(folderPath) })
        items.push({ sep: true })
        items.push({ label: t('rename'), glyph: '✎', action: () => { setRenaming(entry.path); setRenameValue(entry.name) } })
        items.push({ label: t('delete'), glyph: '🗑', danger: true, action: () => doDelete(entry) })
        if (isDir) {
          items.push({ sep: true })
          items.push({ label: pinned.includes(entry.path) ? t('unpin') : t('pin'), glyph: '📌', action: () => onTogglePin(entry.path) })
        }
        items.push({ sep: true })
        items.push({ label: t('ctx.rar'), glyph: '🗜', action: () => doArchive('rar') })
        items.push({ label: t('ctx.zip'), glyph: '🗜', action: () => doArchive('zip') })
        if (!isDir && ARCHIVE_EXTS.has(ext)) {
          items.push({ label: t('ctx.extractHere'), glyph: '📂', action: () => doExtract(false) })
          items.push({ label: t('ctx.extractFolder'), glyph: '📂', action: () => doExtract(true) })
        }
        items.push({ sep: true })
        items.push({ label: t('props'), glyph: 'ℹ', action: () => { setSelection(new Set([entry.path])); setShowDetails(true) } })
        return items
      }

      const crumbs = breadcrumbsOf(folderPath)
      const canBack = (tab.histIndex ?? 0) > 0
      const canForward = (tab.histIndex ?? 0) < (tab.history?.length || 0) - 1

      // Render ---------------------------------------------------------------
      const renderRow = (entry: any) => {
        const selected = selection.has(entry.path)
        const isRenaming = renaming === entry.path
        return h('div', {
          key: entry.path,
          className: 'wx-row',
          'data-selected': selected ? 'true' : 'false',
          role: 'row',
          tabIndex: 0,
          onClick: (event: any) => handleRowClick(event, entry),
          onDoubleClick: () => activate(entry),
          onContextMenu: (event: any) => { event.preventDefault(); openMenu(event.clientX, event.clientY, entry) },
          onTouchStart: (event: any) => startLongPress(event, entry),
          onTouchEnd: cancelLongPress,
          onTouchMove: cancelLongPress,
          onKeyDown: (event: any) => { if (event.key === 'Enter') activate(entry); if (event.key === 'Delete') doDelete(entry); if (event.key === 'F2') { setRenaming(entry.path); setRenameValue(entry.name) } },
        },
        isRenaming
          ? h(Fragment, null,
              h('span', { className: 'wx-row-icon', 'aria-hidden': 'true' }, glyphOf(entry)),
              h('input', {
                className: 'wx-input', value: renameValue, autoFocus: true,
                onChange: (event: any) => setRenameValue(event.target.value),
                onClick: (event: any) => event.stopPropagation(),
                onKeyDown: (event: any) => { if (event.key === 'Enter') doRename(); if (event.key === 'Escape') setRenaming(null) },
                onBlur: () => doRename(),
              }))
          : h(Fragment, null,
              h('span', { className: 'wx-row-icon', 'aria-hidden': 'true' }, glyphOf(entry)),
              viewMode === 'details' ? h(Fragment, null,
                h('span', { className: 'wx-row-name wx-col-name' }, entry.name),
                h('span', { className: 'wx-col wx-col-date' }, formatDate(entry.mtime)),
                h('span', { className: 'wx-col wx-col-type' }, entry.type === 'dir' ? t('new.folder') : (entry.ext || '').toUpperCase()),
                h('span', { className: 'wx-col wx-col-size' }, entry.type === 'dir' ? '' : formatBytes(entry.size)))
              : h('span', { className: 'wx-row-name' }, entry.name)))
      }

      const renderTile = (entry: any) => {
        const selected = selection.has(entry.path)
        return h('button', {
          key: entry.path, type: 'button', className: 'wx-tile', 'data-selected': selected ? 'true' : 'false',
          onClick: (event: any) => handleRowClick(event, entry),
          onDoubleClick: () => activate(entry),
          onContextMenu: (event: any) => { event.preventDefault(); openMenu(event.clientX, event.clientY, entry) },
          onTouchStart: (event: any) => startLongPress(event, entry),
          onTouchEnd: cancelLongPress,
          onTouchMove: cancelLongPress,
        },
        h('span', { className: 'wx-tile-icon', 'aria-hidden': 'true' }, glyphOf(entry)),
        h('span', { className: 'wx-tile-name' }, entry.name))
      }

      return h('div', { className: 'wx-main' },
        // Navigation bar
        h('div', { className: 'wx-nav' },
          h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('sidebar.toggle'), title: t('sidebar.toggle'), onClick: () => setSidebarOpen(!sidebarOpen) }, uiGlyph('menu')),
          h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('back'), title: t('back'), disabled: !canBack, onClick: onBack }, uiGlyph('back')),
          h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('forward'), title: t('forward'), disabled: !canForward, onClick: onForward }, uiGlyph('forward')),
          h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('up'), title: t('up'), disabled: parentOf(folderPath) === null, onClick: () => { const p = parentOf(folderPath); if (p) onNavigate(p) } }, uiGlyph('up')),
          pathEditing
            ? h('input', {
                className: 'wx-path-input', value: pathDraft, autoFocus: true, spellCheck: false,
                'aria-label': t('path.placeholder'),
                onChange: (event: any) => setPathDraft(event.target.value),
                onKeyDown: (event: any) => { if (event.key === 'Enter') { onNavigate(pathDraft); setPathEditing(false) } if (event.key === 'Escape') { setPathDraft(folderPath); setPathEditing(false) } },
                onBlur: () => { onNavigate(pathDraft); setPathEditing(false) },
              })
            : h('div', { className: 'wx-crumbs', onClick: () => { setPathDraft(folderPath); setPathEditing(true) }, role: 'button', title: folderPath },
                crumbs.map((crumb, index) => h(Fragment, { key: crumb.path + index },
                  index > 0 ? h('span', { 'aria-hidden': 'true' }, '\\') : null,
                  h('button', { type: 'button', className: 'wx-crumb', onClick: (event: any) => { event.stopPropagation(); onNavigate(crumb.path) } }, crumb.label)))),
          h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('props'), title: t('props'), 'data-active': showDetails ? 'true' : 'false', onClick: () => setShowDetails(!showDetails) }, uiGlyph('details'))),
        // Command bar
        commandBarOpen
          ? h('div', { className: 'wx-cmd' },
              h('div', { style: { position: 'relative' } },
                h('button', { type: 'button', className: 'wx-btn', 'data-newmenu': 'true', 'data-active': newMenuOpen ? 'true' : 'false', onClick: () => setNewMenuOpen(!newMenuOpen) }, uiGlyph('plus'), ' ', t('new'), ' ', uiGlyph('expand')),
                newMenuOpen ? h('div', { className: 'wx-dropdown', style: { top: '100%', left: 0 } },
                  [{ kind: 'dir', ext: '', key: 'new.folder' }, { kind: 'file', ext: '.txt', key: 'new.txt' }, { kind: 'file', ext: '.md', key: 'new.md' }, { kind: 'file', ext: '.html', key: 'new.html' }, { kind: 'file', ext: '.bat', key: 'new.bat' }].map((item) =>
                    h('button', { key: item.key, type: 'button', className: 'wx-menu-item', onClick: () => { setCreate({ kind: item.kind, ext: item.ext, name: '' }); setNewMenuOpen(false); window.setTimeout(() => createInputRef.current?.focus(), 30) } }, t(item.key)))) : null),
              h('div', { className: 'wx-sep' }),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('cut'), title: t('cut'), disabled: selection.size === 0, onClick: () => onCut(Array.from(selection)) }, uiGlyph('scissors')),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('copy'), title: t('copy'), disabled: selection.size === 0, onClick: () => onCopy(Array.from(selection)) }, uiGlyph('copy')),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('paste'), title: t('paste'), onClick: () => onPaste(folderPath) }, uiGlyph('paste')),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('rename'), title: t('rename'), disabled: selection.size !== 1, onClick: () => { const path = Array.from(selection)[0]; const entry = entries.find((e) => e.path === path); if (entry) { setRenaming(entry.path); setRenameValue(entry.name) } } }, uiGlyph('rename')),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('delete'), title: t('delete'), disabled: selection.size === 0, onClick: () => { const entry = entries.find((e) => e.path === Array.from(selection)[0]); if (entry) doDelete(entry) } }, uiGlyph('trash')),
              h('label', { className: 'wx-btn', title: t('attach') }, uiGlyph('attach'), ' ', t('attach'),
                h('input', { type: 'file', multiple: true, style: { display: 'none' }, onChange: (event: any) => { const files = Array.from(event.target.files || []); if (files.length) onUpload(files); event.target.value = '' } })),
              h('div', { className: 'wx-spacer' }),
              h('div', { style: { position: 'relative' } },
                h('button', { type: 'button', className: 'wx-btn', 'data-sortmenu': 'true', 'data-active': sortMenuOpen ? 'true' : 'false', onClick: () => setSortMenuOpen(!sortMenuOpen) }, uiGlyph('sort'), ' ', t('sort')),
                sortMenuOpen ? h('div', { className: 'wx-dropdown', style: { top: '100%', right: 0 } },
                  [['name', 'sort.name'], ['date', 'sort.date'], ['type', 'sort.type'], ['size', 'sort.size']].map(([key, label]) =>
                    h('button', { key, type: 'button', className: 'wx-menu-item', 'data-active': sortKey === key ? 'true' : 'false', onClick: () => { if (sortKey === key) setSortDir(sortDir === 1 ? -1 : 1); else { setSortKey(key as any); setSortDir(1) } } },
                      t(label), sortKey === key ? (sortDir === 1 ? ' ↑' : ' ↓') : ''))) : null),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('view.details'), title: t('view.details'), 'data-active': viewMode === 'details' ? 'true' : 'false', onClick: () => setViewMode('details') }, '☰'),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('view.icons'), title: t('view.icons'), 'data-active': viewMode === 'icons' ? 'true' : 'false', onClick: () => setViewMode('icons') }, '▦'),
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('cmd.hide'), title: t('cmd.hide'), onClick: () => setCommandBarOpen(false) }, uiGlyph('collapse')))
          : h('div', { className: 'wx-cmd-collapsed' },
              h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('cmd.show'), title: t('cmd.show'), onClick: () => setCommandBarOpen(true) }, uiGlyph('expand'))),
        // Create bar
        create !== null ? h('div', { className: 'wx-create' },
          h('input', {
            ref: createInputRef, className: 'wx-input', value: create.name,
            placeholder: create.kind === 'dir' ? t('folder.name.placeholder') : t('name.placeholder'),
            'aria-label': create.kind === 'dir' ? t('folder.name.placeholder') : t('name.placeholder'),
            spellCheck: false,
            onChange: (event: any) => setCreate(Object.assign({}, create, { name: event.target.value })),
            onKeyDown: (event: any) => { if (event.key === 'Enter') createEntry(); if (event.key === 'Escape') setCreate(null) },
          }),
          h('button', { type: 'button', className: 'wx-btn wx-btn-primary', onClick: createEntry }, t('create')),
          h('button', { type: 'button', className: 'wx-btn', onClick: () => setCreate(null) }, t('cancel'))) : null,
        // Listing
        h('div', {
          ref: listRef, className: 'wx-list', 'data-drag': dragOver ? 'true' : 'false',
          onDragOver: (event: any) => { event.preventDefault(); setDragOver(true) },
          onDragLeave: () => setDragOver(false),
          onDrop: (event: any) => { event.preventDefault(); setDragOver(false); const files = Array.from(event.dataTransfer?.files || []); if (files.length) onUpload(files) },
        },
        loading ? h('div', { className: 'wx-empty', role: 'status' }, t('loading'))
          : error ? h('div', { className: 'wx-empty' },
              h('p', null, describeError(error, t)),
              h('button', { type: 'button', className: 'wx-btn', onClick: () => setReloadTick2() }, t('retry')))
          : sorted.length === 0 ? h('div', { className: 'wx-empty' }, h('p', null, t('empty.folder')), dragOver ? h('p', null, t('drop.hint')) : null)
          : viewMode === 'details'
            ? h(Fragment, null,
                h('div', { className: 'wx-row', style: { position: 'sticky', top: 0, background: 'var(--dsw-alias-bg-base)', zIndex: 1, fontWeight: 600, fontSize: 12, color: 'var(--dsw-alias-label-secondary)' } },
                  h('span', { className: 'wx-row-icon' }),
                  h('span', { className: 'wx-col wx-col-name' }, t('col.name')),
                  h('span', { className: 'wx-col wx-col-date' }, t('col.date')),
                  h('span', { className: 'wx-col wx-col-type' }, t('col.type')),
                  h('span', { className: 'wx-col wx-col-size' }, t('col.size'))),
                sorted.map(renderRow))
            : h('div', { className: 'wx-grid' }, sorted.map(renderTile)),
        dragOver ? h('div', { className: 'wx-note', style: { position: 'absolute', bottom: 8, left: 8 } }, t('drop.hint')) : null),
        // Details panel
        showDetails ? h('div', { className: 'wx-details' },
          h('h4', null, t('details.title')),
          details === null ? h('p', { style: { color: 'var(--dsw-alias-label-secondary)', fontSize: 13 } }, selection.size === 0 ? '—' : t('loading'))
            : h(Fragment, null,
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('col.name')), h('div', { className: 'wx-details-val' }, details.name)),
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('details.type')), h('div', { className: 'wx-details-val' }, details.type === 'dir' ? t('new.folder') : (details.ext || '').toUpperCase() || '—')),
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('details.size')), h('div', { className: 'wx-details-val' }, details.type === 'dir' ? '—' : formatBytes(details.size))),
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('details.created')), h('div', { className: 'wx-details-val' }, formatDate(details.birthtime))),
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('details.modified')), h('div', { className: 'wx-details-val' }, formatDate(details.mtime))),
                h('div', { className: 'wx-details-row' }, h('div', { className: 'wx-details-key' }, t('details.path')), h('div', { className: 'wx-details-val' }, details.path)))) : null,
        // Context menu
        menu !== null ? h('div', {
          className: 'wx-menu',
          style: { left: Math.min(menu.x, window.innerWidth - 250), top: Math.min(menu.y, window.innerHeight - 320) },
          role: 'menu',
        }, menuItems().map((item, index) => item.sep
          ? h('div', { key: 'sep' + index, className: 'wx-menu-sep' })
          : h('button', { key: item.label, type: 'button', className: 'wx-menu-item', 'data-danger': item.danger ? 'true' : 'false', role: 'menuitem', onClick: () => { setMenu(null); item.action() } },
              h('span', { 'aria-hidden': 'true' }, item.glyph), ' ', item.label))) : null)
    }

    // ---------------------------------------------------------------- markdown

    /** Escape HTML special characters. */
    function escapeHtml(text: string): string {
      return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    }

    /** A small, dependency-free markdown renderer (headings, bold, italic, code, lists, links, quotes). */
    function mdToHtml(markdown: string): string {
      const lines = String(markdown).replace(/\r\n?/g, '\n').split('\n')
      const out: string[] = []
      let inCode = false
      let inList: false | 'ul' | 'ol' = false
      let paragraph: string[] = []
      const closeParagraph = () => { if (paragraph.length) { out.push('<p>' + inlineMd(paragraph.join(' ')) + '</p>'); paragraph = [] } }
      const closeList = () => { if (inList) { out.push(inList === 'ul' ? '</ul>' : '</ol>'); inList = false } }
      const inlineMd = (text: string): string => {
        let s = escapeHtml(text)
        s = s.replace(/`([^`]+)`/g, '<code>$1</code>')
        s = s.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
        s = s.replace(/(^|\W)\*([^*]+)\*(?=\W|$)/g, '$1<em>$2</em>')
        s = s.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>')
        return s
      }
      for (const raw of lines) {
        if (/^```/.test(raw.trim())) {
          if (inCode) { out.push('</code></pre>'); inCode = false }
          else { closeParagraph(); closeList(); out.push('<pre><code>'); inCode = true }
          continue
        }
        if (inCode) { out.push(escapeHtml(raw) + '\n'); continue }
        const heading = /^(#{1,6})\s+(.*)$/.exec(raw)
        if (heading !== null) {
          closeParagraph(); closeList()
          const level = heading[1].length
          out.push('<h' + level + '>' + inlineMd(heading[2]) + '</h' + level + '>')
          continue
        }
        if (/^\s*>\s?/.test(raw)) {
          closeParagraph(); closeList()
          out.push('<blockquote>' + inlineMd(raw.replace(/^\s*>\s?/, '')) + '</blockquote>')
          continue
        }
        const ul = /^\s*[-*+]\s+(.*)$/.exec(raw)
        const ol = /^\s*\d+\.\s+(.*)$/.exec(raw)
        if (ul !== null || ol !== null) {
          closeParagraph()
          const want = ul !== null ? 'ul' : 'ol'
          if (inList !== want) { closeList(); out.push(want === 'ul' ? '<ul>' : '<ol>'); inList = want }
          out.push('<li>' + inlineMd((ul !== null ? ul[1] : ol![1])) + '</li>')
          continue
        }
        if (/^\s*(---|\*\*\*|___)\s*$/.test(raw)) { closeParagraph(); closeList(); out.push('<hr>'); continue }
        if (raw.trim() === '') { closeParagraph(); closeList(); continue }
        paragraph.push(raw)
      }
      if (inCode) out.push('</code></pre>')
      closeParagraph(); closeList()
      return out.join('\n')
    }

    // ---------------------------------------------------------------- office quick renderers

    /** Render a .docx to HTML with mammoth. */
    async function renderDocxQuick(buffer: ArrayBuffer): Promise<string> {
      const result = await mammoth.convertToHtml({ arrayBuffer: buffer })
      return result.value
    }

    /** Render the first sheet (plus sheet switcher) of an .xlsx as a table. */
    function renderXlsxQuick(buffer: ArrayBuffer): any {
      const workbook = XLSX.read(buffer, { type: 'array' })
      const sheets = workbook.SheetNames
      return { sheets, workbook }
    }

    /** Extract slide text from a .pptx via JSZip. */
    async function renderPptxQuick(buffer: ArrayBuffer): Promise<string[]> {
      const zip = await JSZip.loadAsync(buffer)
      const slideFiles = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
        .sort((a, b) => {
          const na = parseInt(a.match(/slide(\d+)\.xml/)![1], 10)
          const nb = parseInt(b.match(/slide(\d+)\.xml/)![1], 10)
          return na - nb
        })
      const slides: string[] = []
      for (const name of slideFiles) {
        const xml = await zip.file(name)!.async('string')
        const texts: string[] = []
        const regex = /<a:t>([\s\S]*?)<\/a:t>/g
        let match
        while ((match = regex.exec(xml)) !== null) texts.push(match[1])
        slides.push(texts.join('\n'))
      }
      return slides
    }

    // ---------------------------------------------------------------- file viewer

    function FileViewer(props: any) {
      const { t, tab, rootInfo, showToast, notify } = props
      const filePath: string = tab.filePath || ''
      const ext = extOf(filePath)
      const previewUrl = API + '/preview?path=' + encodeURIComponent(filePath)
      const downloadUrl = API + '/download?path=' + encodeURIComponent(filePath)

      const [text, setText] = useState<string | null>(null)
      const [saved, setSaved] = useState<string>('')
      const [mode, setMode] = useState<'code' | 'plain'>('code')
      const [running, setRunning] = useState(false)
      const [runOutput, setRunOutput] = useState<{ stdout: string; stderr: string; exitCode: number | null; timedOut: boolean } | null>(null)
      const [officeChoice, setOfficeChoice] = useState<'select' | 'pdf' | 'quick'>('select')
      const [officeHtml, setOfficeHtml] = useState<string>('')
      const [officeError, setOfficeError] = useState<string>('')
      const [xlsxData, setXlsxData] = useState<any>(null)
      const [xlsxSheet, setXlsxSheet] = useState(0)
      const [pptxSlides, setPptxSlides] = useState<string[]>([])
      const [zoom, setZoom] = useState(1)
      const [imgSize, setImgSize] = useState<{ w: number; h: number } | null>(null)
      const textareaRef = useRef<HTMLTextAreaElement | null>(null)
      const isCoarse = typeof window.matchMedia === 'function' && window.matchMedia('(pointer:coarse)').matches

      const isText = TEXT_EXTS.has(ext) || ext === ''
      const isScript = SCRIPT_EXTS.has(ext)
      const dirty = text !== null && text !== saved

      // Load text content for text/code viewers.
      useEffect(() => {
        if (!isText && !isScript) return undefined
        let alive = true
        setText(null)
        apiJson(API + '/read?path=' + encodeURIComponent(filePath), undefined, t).then((data) => {
          if (!alive) return
          setText(data.content)
          setSaved(data.content)
        }).catch((error) => {
          if (!alive) return
          showToast(describeError(error, t), 'error')
        })
        return () => { alive = false }
      }, [filePath])

      const save = async () => {
        if (text === null) return
        try {
          await postJson(API + '/write', { path: filePath, content: text })
          setSaved(text)
          notify('toast.saved')
        } catch (error) { showToast(describeError(error, t), 'error') }
      }

      const run = async () => {
        setRunning(true)
        setRunOutput(null)
        try {
          const result = await postJson(API + '/run', { path: filePath, timeoutMs: 60000 })
          setRunOutput(result)
        } catch (error) {
          setRunOutput({ stdout: '', stderr: describeError(error, t), exitCode: null, timedOut: false })
        } finally { setRunning(false) }
      }

      const insertSymbol = (symbol: string) => {
        const el = textareaRef.current
        if (el === null || text === null) return
        const start = el.selectionStart
        const end = el.selectionEnd
        const next = text.slice(0, start) + symbol + text.slice(end)
        setText(next)
        window.requestAnimationFrame(() => { el.focus(); el.setSelectionRange(start + symbol.length, start + symbol.length) })
      }

      const loadOfficeQuick = async () => {
        setOfficeError('')
        setOfficeHtml('')
        setXlsxData(null)
        setPptxSlides([])
        try {
          const response = await fetch(downloadUrl, { credentials: 'same-origin' })
          if (!response.ok) throw new Error('download ' + response.status)
          const buffer = await response.arrayBuffer()
          if (ext === 'docx') {
            setOfficeHtml(await renderDocxQuick(buffer))
          } else if (ext === 'xlsx') {
            setXlsxData(renderXlsxQuick(buffer))
            setXlsxSheet(0)
          } else if (ext === 'pptx') {
            setPptxSlides(await renderPptxQuick(buffer))
          }
          setOfficeChoice('quick')
        } catch (error) {
          setOfficeError(describeError(error, t))
        }
      }

      const downloadButton = h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('image.download'), title: t('image.download'), onClick: () => { const a = document.createElement('a'); a.href = downloadUrl; a.download = baseName(filePath); document.body.appendChild(a); a.click(); a.remove() } }, uiGlyph('download'))

      // Body by type ---------------------------------------------------------
      let body: any
      if (IMAGE_EXTS.has(ext)) {
        body = h('div', { className: 'wx-viewer-body wx-checker', style: { overflow: 'auto' } },
          h('img', {
            className: 'wx-img', src: previewUrl, alt: baseName(filePath),
            style: { transform: 'scale(' + zoom + ')' },
            onLoad: (event: any) => setImgSize({ w: event.target.naturalWidth, h: event.target.naturalHeight }),
            onError: () => showToast(t('no.preview'), 'error'),
          }))
      } else if (ext === 'pdf') {
        body = h('iframe', { className: 'wx-frame', src: previewUrl, title: baseName(filePath) })
      } else if (VIDEO_EXTS.has(ext)) {
        body = h('div', { className: 'wx-viewer-body' },
          h('video', { className: 'wx-video', src: previewUrl, controls: true, preload: 'metadata' }))
      } else if (OFFICE_EXTS.has(ext)) {
        if (officeChoice === 'select') {
          body = h('div', { className: 'wx-office-choice' },
            h('h3', { style: { margin: 0 } }, t('office.title')),
            h('button', { type: 'button', className: 'wx-office-card', onClick: () => setOfficeChoice('pdf') },
              h('strong', null, '📄 ' + t('office.pdf')),
              h('span', { className: 'wx-office-card-sub' }, rootInfo.office?.word || rootInfo.office?.excel || rootInfo.office?.powerpoint ? t('office.converting') : t('error.generic'))),
            h('button', { type: 'button', className: 'wx-office-card', onClick: loadOfficeQuick },
              h('strong', null, '⚡ ' + t('office.quick')),
              h('span', { className: 'wx-office-card-sub' }, ext === 'docx' ? 'mammoth' : ext === 'xlsx' ? 'xlsx' : 'pptx')))
        } else if (officeChoice === 'pdf') {
          body = h('iframe', { className: 'wx-frame', src: API + '/office-pdf?path=' + encodeURIComponent(filePath), title: baseName(filePath) })
        } else {
          body = h('div', { className: 'wx-viewer-body', style: { alignItems: 'stretch', justifyContent: 'flex-start' } },
            officeError ? h('div', { className: 'wx-note' }, officeError)
              : ext === 'docx' ? h('div', { className: 'wx-doc', dangerouslySetInnerHTML: { __html: officeHtml } })
              : ext === 'xlsx' && xlsxData ? h('div', { style: { padding: 12, overflow: 'auto' } },
                  xlsxData.sheets.length > 1 ? h('div', { style: { marginBottom: 8, display: 'flex', gap: 4, flexWrap: 'wrap' } },
                    xlsxData.sheets.map((name: string, index: number) => h('button', { key: name, type: 'button', className: 'wx-btn', 'data-active': index === xlsxSheet ? 'true' : 'false', onClick: () => setXlsxSheet(index) }, t('sheet') + ' ' + (index + 1) + ': ' + name))) : null,
                  renderXlsxTable(xlsxData.workbook, xlsxData.sheets[xlsxSheet]))
              : ext === 'pptx' ? h('div', { style: { padding: 12, overflow: 'auto', width: '100%' } },
                  pptxSlides.length === 0 ? h('p', null, t('no.preview'))
                    : pptxSlides.map((slideText, index) => h('div', { key: index, className: 'wx-slide' },
                        h('div', { style: { fontSize: 11, color: '#888', marginBottom: 8 } }, t('slide') + ' ' + (index + 1)),
                        h('div', { style: { whiteSpace: 'pre-wrap' } }, slideText))))
              : h('p', null, t('no.preview')))
        }
      } else if (isText || isScript) {
        body = h(Fragment, null,
          mode === 'code'
            ? h('textarea', {
                ref: textareaRef, className: 'wx-textarea', value: text === null ? '' : text,
                readOnly: text === null, spellCheck: false,
                'aria-label': baseName(filePath),
                onChange: (event: any) => setText(event.target.value),
                onKeyDown: (event: any) => { if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') { event.preventDefault(); save() } },
              })
            : ext === 'md'
              ? h('div', { className: 'wx-md', dangerouslySetInnerHTML: { __html: mdToHtml(text === null ? '' : text) } })
              : ext === 'html' || ext === 'htm'
                ? h('iframe', { className: 'wx-frame', srcDoc: text === null ? '' : text, sandbox: '', title: baseName(filePath) })
                : h('div', { className: 'wx-plain' }, text === null ? t('loading') : text),
          isCoarse && mode === 'code' ? h('div', { className: 'wx-symbols' },
            ['{', '}', '[', ']', '(', ')', '"', "'", '`', ';', ':', ',', '.', '/', '\\', '=', '<', '>', '#', '-', '|', '_'].map((symbol) =>
              h('button', { key: symbol, type: 'button', className: 'wx-symbol', onClick: () => insertSymbol(symbol) }, symbol))) : null,
          isScript && runOutput !== null ? h('div', { className: 'wx-console' },
            runOutput.stdout ? h('span', null, runOutput.stdout) : null,
            runOutput.stderr ? h('span', { className: 'wx-console-err' }, runOutput.stderr) : null,
            h('div', { style: { marginTop: 6, color: '#888' } }, t('exit.code') + ': ' + (runOutput.timedOut ? 'timeout' : runOutput.exitCode))) : null)
      } else {
        body = h('div', { className: 'wx-empty' },
          h('span', { style: { fontSize: 48 } }, glyphOf({ type: 'file', name: filePath })),
          h('p', null, t('no.preview')),
          h('button', { type: 'button', className: 'wx-btn wx-btn-primary', onClick: () => { const a = document.createElement('a'); a.href = downloadUrl; a.download = baseName(filePath); document.body.appendChild(a); a.click(); a.remove() } }, t('image.download')))
      }

      return h('div', { className: 'wx-viewer' },
        h('div', { className: 'wx-viewer-bar' },
          h('span', { style: { fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '40%' } }, baseName(filePath)),
          h('span', { className: 'wx-badge' }, ext.toUpperCase() || 'FILE'),
          h('div', { className: 'wx-spacer' }),
          // Mode toggle for text
          (isText || isScript) ? h(Fragment, null,
            h('button', { type: 'button', className: 'wx-btn', 'data-active': mode === 'code' ? 'true' : 'false', onClick: () => setMode('code') }, t('code')),
            h('button', { type: 'button', className: 'wx-btn', 'data-active': mode === 'plain' ? 'true' : 'false', onClick: () => setMode('plain') }, t('plain')),
            h('button', { type: 'button', className: 'wx-btn wx-btn-primary', disabled: !dirty, onClick: save }, dirty ? t('save') + ' *' : t('saved'))) : null,
          // Run for scripts
          isScript ? h('button', { type: 'button', className: 'wx-btn wx-btn-primary', disabled: running, onClick: run }, running ? t('running') : '▶ ' + t('run')) : null,
          // Image zoom
          IMAGE_EXTS.has(ext) ? h(Fragment, null,
            h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('image.zoomOut'), onClick: () => setZoom((z) => Math.max(0.2, z - 0.2)) }, '−'),
            imgSize !== null ? h('span', { className: 'wx-badge' }, imgSize.w + '×' + imgSize.h + ' px') : null,
            h('button', { type: 'button', className: 'wx-btn wx-btn-icon', 'aria-label': t('image.zoomIn'), onClick: () => setZoom((z) => Math.min(5, z + 0.2)) }, '+'),
            h('button', { type: 'button', className: 'wx-btn', onClick: () => setZoom(1) }, t('image.reset'))) : null,
          // Office back-to-choice
          OFFICE_EXTS.has(ext) && officeChoice !== 'select' ? h('button', { type: 'button', className: 'wx-btn', onClick: () => setOfficeChoice('select') }, '← ' + t('office.title')) : null,
          downloadButton),
        body)
    }

    /** Render one xlsx sheet as an HTML table. */
    function renderXlsxTable(workbook: any, sheetName: string): any {
      const sheet = workbook.Sheets[sheetName]
      if (sheet === undefined) return null
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw:false }) as any[][]
      const max = Math.min(rows.length, 300)
      return h('table', { className: 'wx-table' },
        rows.slice(0, max).map((row, r) => h('tr', { key: r },
          row.map((cell, c) => h(r === 0 ? 'th' : 'td', { key: c }, cell === undefined || cell === null ? '' : String(cell))))))
    }

    return {
      inject: ['slots', 'locale'],
      apply(ctx: any) {
        ctx.effect(() => ctx.locale.register(NS, { en: EN, es: ES }), 'win11-explorer: dictionaries')
        const t = ctx.locale.bind(NS)
        ctx.slots.inject('main', () => ctx.slots.register({
          name: 'main',
          key: PANEL_ID,
          locale: NS,
        }, ExplorerPage))
        ctx.slots.inject('sidebar.panellist', () => ctx.slots.register({
          name: 'sidebar.panellist',
          id: PANEL_ID,
          order: 21,
          locale: NS,
          label: () => t('panel'),
        }, PanelIcon))
      },
    }
  },
})
