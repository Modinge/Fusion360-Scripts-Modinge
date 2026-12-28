import adsk.core, adsk.fusion, traceback, os, pathlib, webbrowser, html
from datetime import datetime

# Global list to keep event handlers active
handlers = []

# Results of the last export, shown in the final window
report = {'ok': 0, 'errors': [], 'done': False}

# Custom event used to open the final window once the main window has closed
CUSTOM_EVENT_ID = 'ModingeFusion360Exporter_Success_Event'

def clean_filename(text):
    # Keep letters, numbers, spaces, '_' and '-' (removes characters Windows does not allow)
    return "".join(c for c in str(text) if c.isalnum() or c in (' ', '_', '-')).strip()

def run(context):
    ui = None
    try:
        app = adsk.core.Application.get()
        ui = app.userInterface
        design = adsk.fusion.Design.cast(app.activeProduct)
        if not design:
            ui.messageBox('No active design found.')
            return

        # --- EVENT 1: MAIN CONFIGURATION WINDOW ---
        class DialogCreatedHandler(adsk.core.CommandCreatedEventHandler):
            def __init__(self):
                super().__init__()
            def notify(self, args):
                try:
                    cmd = args.command
                    inputs = cmd.commandInputs

                    # MODINGE Logo
                    script_dir = os.path.dirname(os.path.realpath(__file__))
                    logo_path = os.path.join(script_dir, 'recursos', 'MODINGE-logo-19.png')
                    logo_uri = pathlib.Path(logo_path).as_uri()

                    html_logo = f'<div align="center"><img src="{logo_uri}" height="85"></div>'
                    txt_logo = inputs.addTextBoxCommandInput('img_banner', '', html_logo, 4, True)
                    txt_logo.isFullWidth = True

                    # 1. Basic Settings
                    txt_name = inputs.addTextBoxCommandInput('txt_step1', '', '<b>1. Basic Settings</b>', 1, True)
                    txt_name.isFullWidth = True
                    
                    default_name = design.parentDocument.name if design.parentDocument else 'Export'
                    inputs.addStringValueInput('base_name', 'Base name:', default_name)

                    inputs.addStringValueInput('txt_suffix', 'Sufijo:', '')
                    
                    current_date = datetime.now().strftime("%d-%m-%Y")
                    inputs.addStringValueInput('txt_date', 'Fecha:', current_date)

                    btn_browse = inputs.addBoolValueInput('btn_browse', 'Location:', False, '', False)
                    btn_browse.text = '📂 Browse Folder...'
                    
                    txt_path = inputs.addStringValueInput('txt_path', 'Destination:', 'Select a folder...')
                    txt_path.isReadOnly = True

                    # 2. Formats
                    format_group = inputs.addGroupCommandInput('format_group', '2. Export Formats')
                    format_group.isExpanded = True 
                    format_group.children.addBoolValueInput('chk_stl', 'Export .stl', True, '', True)
                    format_group.children.addBoolValueInput('chk_3mf', 'Export .3mf', True, '', True)
                    format_group.children.addBoolValueInput('chk_f3d', 'Export .f3d', True, '', True)
                    format_group.children.addBoolValueInput('chk_step', 'Export .step', True, '', True)
                    format_group.children.addBoolValueInput('chk_iges', 'Export .iges', True, '', True)

                    # 3. Scope
                    scope_group = inputs.addGroupCommandInput('scope_group', '3. What do you want to export?')
                    scope_group.isExpanded = True
                    scope_group.children.addBoolValueInput('chk_scope_root', 'Entire Design (Root)', True, '', True)
                    scope_group.children.addBoolValueInput('chk_scope_bodies', 'Individual Components / Bodies', True, '', True)

                    # Note
                    html_footer = '<div style="color:#d9534f; font-size: 11px;"><i><b>Note:</b> Exporting many bodies in multiple formats may take some time.</i></div><hr>'
                    txt_footer = inputs.addTextBoxCommandInput('txt_footer', '', html_footer, 1, True)
                    txt_footer.isFullWidth = True

                    # Main Contact Button
                    btn_bio = inputs.addBoolValueInput('btn_link_bio', '', False, '', False)
                    btn_bio.text = '📱 Contact Information'
                    btn_bio.isFullWidth = True

                    onInputChanged = UIInputChangedHandler()
                    cmd.inputChanged.add(onInputChanged)
                    handlers.append(onInputChanged)

                    onExecute = ExecuteHandler()
                    cmd.execute.add(onExecute)
                    handlers.append(onExecute)

                    onDestroy = MainDestroyHandler()
                    cmd.destroy.add(onDestroy)
                    handlers.append(onDestroy)

                except:
                    if ui: ui.messageBox('Error creating interface:\n{}'.format(traceback.format_exc()))

        class UIInputChangedHandler(adsk.core.InputChangedEventHandler):
            def __init__(self):
                super().__init__()
            def notify(self, args):
                try:
                    cmdInput = args.input
                    if cmdInput.id == 'btn_browse':
                        folderDlg = ui.createFolderDialog()
                        folderDlg.title = 'Select destination folder'
                        if folderDlg.showDialog() == adsk.core.DialogResults.DialogOK:
                            args.inputs.itemById('txt_path').value = folderDlg.folder
                    elif cmdInput.id == 'btn_link_bio':
                        webbrowser.open('https://lnk.bio/ModInge')
                except:
                    pass

        class ExecuteHandler(adsk.core.CommandEventHandler):
            def __init__(self):
                super().__init__()
            def notify(self, args):
                try:
                    inputs = args.command.commandInputs
                    base_name = inputs.itemById('base_name').value
                    suffix = inputs.itemById('txt_suffix').value
                    date_val = inputs.itemById('txt_date').value
                    dest_path = inputs.itemById('txt_path').value

                    if dest_path == 'Select a folder...' or not os.path.exists(dest_path):
                        ui.messageBox('Please select a valid destination folder using the "Browse Folder..." button.')
                        args.executeFailed = True
                        return

                    formats_to_process = []
                    if inputs.itemById('chk_stl').value: formats_to_process.append('.stl')
                    if inputs.itemById('chk_3mf').value: formats_to_process.append('.3mf')
                    if inputs.itemById('chk_f3d').value: formats_to_process.append('.f3d')
                    if inputs.itemById('chk_step').value: formats_to_process.append('.step')
                    if inputs.itemById('chk_iges').value: formats_to_process.append('.iges')

                    exp_root = inputs.itemById('chk_scope_root').value
                    exp_bodies = inputs.itemById('chk_scope_bodies').value

                    if not formats_to_process:
                        ui.messageBox("You must select at least one format.")
                        args.executeFailed = True
                        return
                    if not exp_root and not exp_bodies:
                        ui.messageBox("You must select at least one export scope.")
                        args.executeFailed = True
                        return

                    exportMgr = design.exportManager

                    base_name = clean_filename(base_name) or 'Export'
                    global_suffix = ""
                    if suffix: global_suffix += f" {clean_filename(suffix)}"
                    if date_val: global_suffix += f" -{clean_filename(date_val)}"

                    folder_paths = {}
                    for ext in formats_to_process:
                        clean_ext = ext.replace('.', '').upper()
                        folder_ext_name = f"{clean_ext} - {base_name}{global_suffix}"
                        path_dir = os.path.join(dest_path, folder_ext_name)
                        if not os.path.exists(path_dir):
                            os.makedirs(path_dir)
                        folder_paths[ext] = path_dir

                    # Results of this run: exported files and failures (shown in the final window)
                    report['ok'] = 0
                    report['errors'] = []
                    used_paths = set()

                    def unique_path(ext, name):
                        # Two parts with the same name must not overwrite each other: add _2, _3...
                        candidate = os.path.join(folder_paths[ext], f"{name}{ext}")
                        n = 2
                        while candidate.lower() in used_paths:
                            candidate = os.path.join(folder_paths[ext], f"{name}_{n}{ext}")
                            n += 1
                        used_paths.add(candidate.lower())
                        return candidate

                    def do_export(make_opts, full_path):
                        try:
                            exportMgr.execute(make_opts())
                            report['ok'] += 1
                        except Exception as e:
                            report['errors'].append(f"{os.path.basename(full_path)}: {e}")
                        adsk.doEvents()

                    # 1. Export the Root / Complete Assembly
                    if exp_root:
                        file_name = f"{base_name}{global_suffix}"
                        root = design.rootComponent
                        for ext in formats_to_process:
                            full_path = unique_path(ext, file_name)
                            if ext == '.stl': make = lambda fp=full_path: exportMgr.createSTLExportOptions(root, fp)
                            elif ext == '.3mf': make = lambda fp=full_path: exportMgr.createC3MFExportOptions(root, fp)
                            elif ext == '.f3d': make = lambda fp=full_path: exportMgr.createFusionArchiveExportOptions(fp)
                            elif ext == '.step': make = lambda fp=full_path: exportMgr.createSTEPExportOptions(fp, root)
                            elif ext == '.iges': make = lambda fp=full_path: exportMgr.createIGESExportOptions(fp, root)
                            do_export(make, full_path)

                    # 2. Export individual Components (STEP / IGES) and Bodies (STL / 3MF)
                    if exp_bodies:
                        for comp in design.allComponents:
                            is_root = (comp == design.rootComponent)
                            if not is_root:
                                occurrences = design.rootComponent.allOccurrencesByComponent(comp)
                                if occurrences.count == 0:
                                    continue
                                if not any(occ.isVisible for occ in occurrences):
                                    continue

                                # Complete component for CAD formats (STEP / IGES)
                                cad_file_name = f"{clean_filename(comp.name)}{global_suffix}"
                                for ext in ['.step', '.iges']:
                                    if ext in formats_to_process:
                                        full_path = unique_path(ext, cad_file_name)
                                        if ext == '.step': make = lambda fp=full_path, c=comp: exportMgr.createSTEPExportOptions(fp, c)
                                        else: make = lambda fp=full_path, c=comp: exportMgr.createIGESExportOptions(fp, c)
                                        do_export(make, full_path)

                            # Individual bodies for mesh formats (STL / 3MF).
                            # Bodies placed directly in the root are included too.
                            for body in comp.bRepBodies:
                                if not body.isVisible:
                                    continue
                                body_name = body.name if is_root else f"{comp.name}_{body.name}"
                                body_file_name = f"{clean_filename(body_name)}{global_suffix}"
                                for ext in ['.stl', '.3mf']:
                                    if ext in formats_to_process:
                                        full_path = unique_path(ext, body_file_name)
                                        if ext == '.stl': make = lambda fp=full_path, b=body: exportMgr.createSTLExportOptions(b, fp)
                                        else: make = lambda fp=full_path, b=body: exportMgr.createC3MFExportOptions(b, fp)
                                        do_export(make, full_path)

                    # The final window opens when this window closes (see MainDestroyHandler)
                    report['done'] = True

                except:
                    if ui: ui.messageBox('Error exporting:\n{}'.format(traceback.format_exc()))

        class MainDestroyHandler(adsk.core.CommandEventHandler):
            def __init__(self):
                super().__init__()
            def notify(self, args):
                try:
                    if report.get('done'):
                        report['done'] = False
                        app.fireCustomEvent(CUSTOM_EVENT_ID)
                    else:
                        adsk.terminate()
                except:
                    pass

        class SuccessTriggerHandler(adsk.core.CustomEventHandler):
            def __init__(self):
                super().__init__()
            def notify(self, args):
                try:
                    show_success_dialog(ui)
                except:
                    if ui: ui.messageBox('Error:\n{}'.format(traceback.format_exc()))
                    adsk.terminate()

        # Clean start: remove what a previous run may have left registered,
        # so running the script twice does not duplicate windows.
        for old_id in ('ModingeFusion360Exporter', 'ModingeFusion360Exporter_Final'):
            old_def = ui.commandDefinitions.itemById(old_id)
            if old_def: old_def.deleteMe()
        cmdDef = ui.commandDefinitions.addButtonDefinition('ModingeFusion360Exporter', 'Export Files', '')

        try: app.unregisterCustomEvent(CUSTOM_EVENT_ID)
        except: pass
        custom_event = app.registerCustomEvent(CUSTOM_EVENT_ID)
        onSuccessTrigger = SuccessTriggerHandler()
        custom_event.add(onSuccessTrigger)
        handlers.append(onSuccessTrigger)

        onCommandCreated = DialogCreatedHandler()
        cmdDef.commandCreated.add(onCommandCreated)
        handlers.append(onCommandCreated)
        cmdDef.execute()
        adsk.autoTerminate(False)

    except:
        if ui: ui.messageBox('Error:\n{}'.format(traceback.format_exc()))

def show_success_dialog(ui):
    cmdDefFinal = ui.commandDefinitions.itemById('ModingeFusion360Exporter_Final')
    if cmdDefFinal: cmdDefFinal.deleteMe()
    cmdDefFinal = ui.commandDefinitions.addButtonDefinition('ModingeFusion360Exporter_Final', 'Process Completed', '')

    class FinalDialogCreatedHandler(adsk.core.CommandCreatedEventHandler):
        def __init__(self):
            super().__init__()
        def notify(self, args):
            cmd = args.command
            cmd.isOKButtonVisible = False
            cmd.cancelButtonText = 'Close'
            inputs = cmd.commandInputs

            errors = report['errors']
            if not errors:
                html_msg = (
                    '<div align="center">'
                    '<p style="font-size: 13px;"><b>Export Successful!</b></p>'
                    f'<p>{report["ok"]} files have been correctly organized.</p>'
                    '<p style="font-size: 11px;">If you have any questions or need technical support, feel free to contact me.</p>'
                    '</div>'
                )
                rows = 4
            else:
                shown = ''.join(f'<li>{html.escape(e)}</li>' for e in errors[:8])
                more = f'<p>... and {len(errors) - 8} more.</p>' if len(errors) > 8 else ''
                html_msg = (
                    '<div>'
                    f'<p style="font-size: 13px; color:#d9534f;"><b>Export finished with {len(errors)} error(s)</b></p>'
                    f'<p>{report["ok"]} files exported. These could not be exported:</p>'
                    f'<ul style="font-size: 11px;">{shown}</ul>{more}'
                    '<p style="font-size: 11px;">If you need technical support, feel free to contact me.</p>'
                    '</div>'
                )
                rows = 10
            txt = inputs.addTextBoxCommandInput('txt_final', '', html_msg, rows, True)
            txt.isFullWidth = True

            btn_final = inputs.addBoolValueInput('btn_link_final', '', False, '', False)
            btn_final.text = '📱 Contact Information'
            btn_final.isFullWidth = True

            onInputChangedFinal = UIInputChangedFinalHandler()
            cmd.inputChanged.add(onInputChangedFinal)
            handlers.append(onInputChangedFinal)

            onDestroyFinal = FinalDestroyHandler()
            cmd.destroy.add(onDestroyFinal)
            handlers.append(onDestroyFinal)

    class UIInputChangedFinalHandler(adsk.core.InputChangedEventHandler):
        def __init__(self):
            super().__init__()
        def notify(self, args):
            if args.input.id == 'btn_link_final':
                webbrowser.open('https://lnk.bio/ModInge')

    class FinalDestroyHandler(adsk.core.CommandEventHandler):
        def __init__(self):
            super().__init__()
        def notify(self, args):
            # Closing the final window ends the script
            adsk.terminate()

    onCreatedFinal = FinalDialogCreatedHandler()
    cmdDefFinal.commandCreated.add(onCreatedFinal)
    handlers.append(onCreatedFinal)
    cmdDefFinal.execute()

def stop(context):
    try:
        app = adsk.core.Application.get()
        ui = app.userInterface
        try: app.unregisterCustomEvent(CUSTOM_EVENT_ID)
        except: pass
        for old_id in ('ModingeFusion360Exporter', 'ModingeFusion360Exporter_Final'):
            old_def = ui.commandDefinitions.itemById(old_id)
            if old_def: old_def.deleteMe()
        handlers.clear()
    except:
        pass
