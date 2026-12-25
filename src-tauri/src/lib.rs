use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::Mutex;
use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{AppHandle, Manager, WebviewUrl, WebviewWindowBuilder};
use tauri_plugin_decorum::WebviewWindowExt;

// macOS-only: the native menu-bar builder. See src/native-menu.ts for the frontend half.
#[cfg(target_os = "macos")]
mod macos_menu;

static WINDOW_COUNTER: AtomicUsize = AtomicUsize::new(1);

/// Files the OS asked us to open outside argv (macOS Finder / "Open with" deliver an Apple
/// event). They wait here until a window fetches them with `cli_args` / `take_pending_opens`.
static PENDING_OPENS: Mutex<Vec<String>> = Mutex::new(Vec::new());

fn take_pending() -> Vec<String> {
    std::mem::take(&mut *PENDING_OPENS.lock().unwrap_or_else(|e| e.into_inner()))
}

/// Read a file and return its raw bytes (zero JSON overhead).
#[tauri::command]
fn read_file(path: String) -> Result<Response, String> {
    let bytes = std::fs::read(&path).map_err(|e| format!("{}: {}", path, e))?;
    Ok(Response::new(bytes))
}

/// Write raw bytes to a file. The path travels in the `x-path` header (URL-encoded),
/// the body is the file content. Writes to a temp file first, then renames.
#[tauri::command]
fn write_file(request: Request<'_>) -> Result<(), String> {
    let path = request
        .headers()
        .get("x-path")
        .and_then(|v| v.to_str().ok())
        .map(|s| url_decode(s))
        .ok_or("missing path")?;
    let data: &[u8] = match request.body() {
        InvokeBody::Raw(b) => b.as_slice(),
        InvokeBody::Json(_) => return Err("expected raw body".into()),
    };
    replace_file(&path, data)
}

/// Put `data` in place of a file so that a crash or a full disk never leaves half of it: the new
/// content is written and flushed beside it first, then takes its name.
fn replace_file(path: &str, data: &[u8]) -> Result<(), String> {
    use std::io::Write;
    // Renaming over a symbolic link would replace the link; write to the file it points at.
    let is_link = std::fs::symlink_metadata(path).map(|m| m.file_type().is_symlink()).unwrap_or(false);
    let target = if is_link { std::fs::canonicalize(path).unwrap_or_else(|_| path.into()) } else { std::path::PathBuf::from(path) };
    let mut tmp = target.clone().into_os_string();
    tmp.push(".omtmp");
    let written = std::fs::File::create(&tmp).and_then(|mut f| {
        f.write_all(data)?;
        f.sync_all()
    });
    #[cfg(unix)]
    if let Ok(m) = std::fs::metadata(&target) {
        let _ = std::fs::set_permissions(&tmp, m.permissions());
    }
    let replaced = written.and_then(|_| std::fs::rename(&tmp, &target));
    if let Err(e) = replaced {
        // The folder may not be writable, or another program may hold the file: write into it
        // directly. The copy beside it goes only once that worked.
        std::fs::write(&target, data).map_err(|e2| format!("{}: {} / {}", path, e, e2))?;
        let _ = std::fs::remove_file(&tmp);
    }
    Ok(())
}

#[tauri::command]
fn read_text_file(path: String) -> Result<String, String> {
    std::fs::read_to_string(&path).map_err(|e| format!("{}: {}", path, e))
}

#[tauri::command]
fn file_exists(path: String) -> bool {
    std::path::Path::new(&path).exists()
}

/// Command-line arguments (file paths to open) for the first window, plus any files the OS
/// handed over by event (macOS) before the window asked.
#[tauri::command]
fn cli_args() -> Vec<String> {
    let mut args: Vec<String> = std::env::args().skip(1).filter(|a| !a.starts_with('-')).collect();
    args.extend(take_pending());
    args
}

/// Files delivered by the OS since the last call (see `PENDING_OPENS`); the frontend polls
/// this when it receives an `open-files` event.
#[tauri::command]
fn take_pending_opens() -> Vec<String> {
    take_pending()
}

/// Open another document in a new window of this process (fast: no new process).
///
/// `async` is load-bearing: a plain command runs on the main thread, and building a webview
/// there blocks the event loop that WebView2 needs to finish creating the new webview. The
/// call never returns, and with the loop dead the whole app stops answering - no more file
/// dialogs, no saving, no closing the window. Off the main thread the loop keeps running.
#[tauri::command(async)]
fn open_window(app: AppHandle, path: Option<String>) -> Result<String, String> {
    create_window(&app, path).map_err(|e| e.to_string())
}

fn create_window(app: &AppHandle, path: Option<String>) -> tauri::Result<String> {
    let n = WINDOW_COUNTER.fetch_add(1, Ordering::SeqCst);
    let label = format!("doc{}", n);
    let mut url = String::from("index.html");
    if let Some(p) = path {
        url.push_str("?file=");
        url.push_str(&url_encode(&p));
    }
    let mut builder = WebviewWindowBuilder::new(app, &label, WebviewUrl::App(url.into()))
        .title("OfficeMini")
        .inner_size(1100.0, 820.0)
        .min_inner_size(520.0, 360.0)
        .visible(false)
        .zoom_hotkeys_enabled(false);
    // Cascade relative to the focused window.
    if let Some(w) = app.webview_windows().values().find(|w| w.is_focused().unwrap_or(false)) {
        if let Ok(pos) = w.outer_position() {
            builder = builder.position((pos.x + 32) as f64, (pos.y + 32) as f64);
        }
    }
    let win = builder.build()?;
    let _ = win.create_overlay_titlebar();   // custom titlebar: our own window controls + snap
    harden_webview(&win);
    Ok(label)
}

/// Persist small JSON settings (recent files, window prefs) in the app config dir.
#[tauri::command]
fn load_settings(app: AppHandle) -> Result<String, String> {
    let dir = app.path().app_config_dir().map_err(|e| e.to_string())?;
    let p = dir.join("settings.json");
    Ok(std::fs::read_to_string(p).unwrap_or_else(|_| "{}".into()))
}

#[tauri::command]
fn save_settings(app: AppHandle, json: String) -> Result<(), String> {
    let dir = app.path().app_config_dir().map_err(|e| e.to_string())?;
    std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
    std::fs::write(dir.join("settings.json"), json).map_err(|e| e.to_string())
}

#[derive(serde::Serialize)]
struct FileInfo {
    name: String,
    path: String,
    size: u64,
    mtime: u64,
}

fn mtime_secs(md: &std::fs::Metadata) -> u64 {
    md.modified()
        .ok()
        .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

/// Per-user data directory for recovery copies (created on demand).
#[tauri::command]
fn recovery_dir(app: AppHandle) -> Result<String, String> {
    let dir = app.path().app_data_dir().map_err(|e| e.to_string())?.join("recovery");
    std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
    Ok(dir.to_string_lossy().into_owned())
}

#[tauri::command]
fn list_files(dir: String) -> Result<Vec<FileInfo>, String> {
    let mut out = Vec::new();
    let rd = match std::fs::read_dir(&dir) {
        Ok(rd) => rd,
        Err(_) => return Ok(out),
    };
    for entry in rd.flatten() {
        if let Ok(md) = entry.metadata() {
            if md.is_file() {
                out.push(FileInfo {
                    name: entry.file_name().to_string_lossy().into_owned(),
                    path: entry.path().to_string_lossy().into_owned(),
                    size: md.len(),
                    mtime: mtime_secs(&md),
                });
            }
        }
    }
    Ok(out)
}

#[tauri::command]
fn delete_file(path: String) -> Result<(), String> {
    match std::fs::remove_file(&path) {
        Ok(()) => Ok(()),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(()),
        Err(e) => Err(format!("{}: {}", path, e)),
    }
}

/// Modification time in seconds since the epoch, or null when the file does not exist.
#[tauri::command]
fn file_mtime(path: String) -> Option<u64> {
    std::fs::metadata(&path).ok().map(|md| mtime_secs(&md))
}

/// Open a link with the OS default handler. The address comes from a document somebody may have
/// received by mail, so only web and mail addresses are accepted (not programs or files), and it
/// never passes through a command line where `&` would start another command.
#[tauri::command]
fn open_external(url: String) -> Result<(), String> {
    let url = url.trim();
    let scheme = url.split(':').next().unwrap_or("").to_ascii_lowercase();
    if !url.contains(':') || !["http", "https", "mailto", "tel", "sms", "ftp", "ftps"].contains(&scheme.as_str()) || url.chars().any(|c| c.is_control()) {
        return Err(format!("This link cannot be opened: {}", url));
    }
    #[cfg(target_os = "windows")]
    {
        use windows::core::{w, HSTRING};
        use windows::Win32::UI::{Shell::ShellExecuteW, WindowsAndMessaging::SW_SHOWNORMAL};
        let r = unsafe { ShellExecuteW(None, w!("open"), &HSTRING::from(url), None, None, SW_SHOWNORMAL) };
        if r.0 as isize <= 32 {
            return Err(format!("Could not open {}", url));
        }
    }
    #[cfg(target_os = "linux")]
    {
        std::process::Command::new("xdg-open").arg(url).spawn().map_err(|e| e.to_string())?;
    }
    #[cfg(target_os = "macos")]
    {
        std::process::Command::new("open").arg(url).spawn().map_err(|e| e.to_string())?;
    }
    Ok(())
}

/// WebView2 ships browser accelerator keys (Ctrl+P print, Ctrl+F find bar, F5 reload,
/// Ctrl+S "save page"...) that would fight the editor's own shortcuts. Turn them off,
/// along with the stock context menu (the app draws its own). Editing keys
/// (Ctrl+C/V/X/Z/Y/A) are unaffected by this setting.
#[cfg(windows)]
fn harden_webview(win: &tauri::WebviewWindow) {
    use webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2Settings3;
    use windows::core::Interface;
    let handle = win.clone();
    let _ = win.with_webview(move |webview| unsafe {
        let core = match webview.controller().CoreWebView2() {
            Ok(c) => c,
            Err(_) => return,
        };
        let settings = match core.Settings() {
            Ok(s) => s,
            Err(_) => return,
        };
        let _ = settings.SetAreDefaultContextMenusEnabled(false);
        let _ = settings.SetIsZoomControlEnabled(false);
        if let Ok(s3) = settings.cast::<ICoreWebView2Settings3>() {
            let _ = s3.SetAreBrowserAcceleratorKeysEnabled(false);
        }
        close_without_the_page(&webview.controller(), &core, &handle);
    });
}

/// The window's X and Alt+F4 both go through the page. When its script hangs, neither would do
/// anything and the window could not be closed at all. So Alt+F4 is taken here, before the page gets
/// it, and when the page stops answering the user is asked whether to close it.
#[cfg(windows)]
unsafe fn close_without_the_page(
    controller: &webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2Controller,
    core: &webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2,
    win: &tauri::WebviewWindow,
) {
    use std::sync::atomic::AtomicBool;
    use std::sync::Arc;
    use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogKind};
    use webview2_com::Microsoft::Web::WebView2::Win32::*;
    use webview2_com::{AcceleratorKeyPressedEventHandler, ProcessFailedEventHandler};
    const VK_F4: u32 = 0x73;
    let mut token = 0i64;
    let w = win.clone();
    let _ = controller.add_AcceleratorKeyPressed(
        &AcceleratorKeyPressedEventHandler::create(Box::new(move |_, args| {
            let Some(args) = args else { return Ok(()) };
            let (mut kind, mut key) = (COREWEBVIEW2_KEY_EVENT_KIND::default(), 0u32);
            args.KeyEventKind(&mut kind)?;
            args.VirtualKey(&mut key)?;
            if kind == COREWEBVIEW2_KEY_EVENT_KIND_SYSTEM_KEY_DOWN && key == VK_F4 {
                args.SetHandled(true)?;
                let _ = w.close();
            }
            Ok(())
        })),
        &mut token,
    );
    let (w, asking) = (win.clone(), Arc::new(AtomicBool::new(false)));
    let _ = core.add_ProcessFailed(
        &ProcessFailedEventHandler::create(Box::new(move |_, args| {
            let Some(args) = args else { return Ok(()) };
            let mut kind = COREWEBVIEW2_PROCESS_FAILED_KIND::default();
            args.ProcessFailedKind(&mut kind)?;
            let gone = kind == COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_EXITED;
            if !gone && kind != COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_UNRESPONSIVE { return Ok(()); }
            if asking.swap(true, Ordering::SeqCst) { return Ok(()); }
            let (win, asking) = (w.clone(), asking.clone());
            w.dialog()
                .message("This window has stopped responding. Close it? What was not saved since the last recovery copy is lost.")
                .title("OfficeMini")
                .kind(MessageDialogKind::Warning)
                .buttons(MessageDialogButtons::OkCancelCustom("Close".into(), "Wait".into()))
                .parent(&w)
                .show(move |close| {
                    asking.store(false, Ordering::SeqCst);
                    if close { let _ = win.destroy(); }
                });
            Ok(())
        })),
        &mut token,
    );
}

/// How long a page may take to put unsaved work away once its window is to close.
const CLOSE_WAIT: std::time::Duration = std::time::Duration::from_secs(5);

/// A window that is to close waits for its page, which keeps a recovery copy of unsaved work and then
/// destroys the window. This makes sure it goes in any case: after CLOSE_WAIT, or at once when the
/// user asks again because nothing seems to happen.
fn close_in_any_case(window: &tauri::Window) {
    use std::collections::HashMap;
    use std::time::{Duration, Instant};
    static ASKED: Mutex<Option<HashMap<String, Instant>>> = Mutex::new(None);
    let label = window.label().to_string();
    let mut asked = ASKED.lock().unwrap_or_else(|e| e.into_inner());
    let list = asked.get_or_insert_with(HashMap::new);
    match list.get(&label) {
        Some(first) if first.elapsed() < Duration::from_secs(2) => return,
        Some(_) => { list.remove(&label); let _ = window.destroy(); return; }
        None => { list.insert(label.clone(), Instant::now()); }
    }
    drop(asked);
    let window = window.clone();
    std::thread::spawn(move || {
        std::thread::sleep(CLOSE_WAIT);
        if let Some(list) = ASKED.lock().unwrap_or_else(|e| e.into_inner()).as_mut() { list.remove(&label); }
        let _ = window.destroy();   // does nothing when it is gone already
    });
}

/// CSS pixels per physical inch of the monitor showing the window, from the monitor's
/// reported physical size. Lets "Actual size" show paper at its real dimensions. None when
/// the platform cannot tell (then 100% = 96 px per inch, the Word convention).
#[tauri::command]
fn css_px_per_inch(window: tauri::WebviewWindow) -> Option<f64> {
    css_px_per_inch_impl(&window).filter(|v| (40.0..600.0).contains(v))
}

#[cfg(target_os = "linux")]
fn css_px_per_inch_impl(win: &tauri::WebviewWindow) -> Option<f64> {
    use gtk::prelude::*;
    let gtk_win = win.gtk_window().ok()?;
    let gdk_win = gtk_win.window()?;
    let monitor = gtk_win.display().monitor_at_window(&gdk_win)?;
    let mm = monitor.width_mm() as f64;
    let px = monitor.geometry().width() as f64; // logical pixels == CSS pixels
    if mm <= 0.0 || px <= 0.0 { return None; }
    Some(px / mm * 25.4)
}

#[cfg(windows)]
fn css_px_per_inch_impl(win: &tauri::WebviewWindow) -> Option<f64> {
    use windows::Win32::Graphics::Gdi::{GetDC, GetDeviceCaps, ReleaseDC, HORZRES, HORZSIZE};
    let scale = win.scale_factor().ok()?;
    unsafe {
        let hdc = GetDC(None);
        if hdc.is_invalid() { return None; }
        let mm = GetDeviceCaps(Some(hdc), HORZSIZE) as f64;
        let px = GetDeviceCaps(Some(hdc), HORZRES) as f64; // physical pixels (the app is DPI aware)
        ReleaseDC(None, hdc);
        if mm <= 0.0 || px <= 0.0 || scale <= 0.0 { return None; }
        Some(px / mm * 25.4 / scale)
    }
}

#[cfg(not(any(windows, target_os = "linux")))]
fn css_px_per_inch_impl(_win: &tauri::WebviewWindow) -> Option<f64> { None }

#[cfg(target_os = "linux")]
fn harden_webview(win: &tauri::WebviewWindow) {
    use gtk::prelude::*;
    // The webview paints every pixel of the window, so GTK's own CSS background fill is wasted
    // work: a full-window software memset on every redraw, and at the 2x buffer scale GTK3 uses
    // on fractional-scale Wayland outputs it dominated the main thread (sampled with gdb).
    // An app-paintable window skips that fill.
    if let Ok(gtk_win) = win.gtk_window() {
        gtk_win.set_app_paintable(true);
    }
}

#[cfg(not(any(windows, target_os = "linux")))]
fn harden_webview(_win: &tauri::WebviewWindow) {}

/// Write the window's printable content straight to a PDF file, no dialog. The frontend has
/// already switched to the print layout (page view, 100%, light theme); `width_mm`/`height_mm`
/// are the document's paper size and margins are zero (the pages carry their own margins).
/// macOS has no silent path here: the frontend uses the print dialog's "Save as PDF" instead.
#[tauri::command]
async fn export_pdf(window: tauri::WebviewWindow, path: String, width_mm: f64, height_mm: f64) -> Result<(), String> {
    if !(width_mm > 10.0 && height_mm > 10.0) {
        return Err("invalid page size".into());
    }
    let (tx, rx) = std::sync::mpsc::channel::<Result<(), String>>();
    start_pdf_export(&window, path, width_mm, height_mm, tx)?;
    tauri::async_runtime::spawn_blocking(move || {
        rx.recv_timeout(std::time::Duration::from_secs(180))
            .unwrap_or_else(|_| Err("PDF export timed out".into()))
    })
    .await
    .map_err(|e| e.to_string())?
}

#[cfg(target_os = "linux")]
thread_local! {
    // WebKit's print operation must outlive the call that starts it; released when it finishes.
    static PDF_OP: std::cell::RefCell<Option<webkit2gtk::PrintOperation>> = const { std::cell::RefCell::new(None) };
}

#[cfg(target_os = "linux")]
fn start_pdf_export(window: &tauri::WebviewWindow, path: String, w: f64, h: f64, tx: std::sync::mpsc::Sender<Result<(), String>>) -> Result<(), String> {
    window
        .with_webview(move |wv| {
            use webkit2gtk::{PrintOperation, PrintOperationExt};
            let uri = match gtk::glib::filename_to_uri(&path, None) {
                Ok(u) => u,
                Err(e) => { let _ = tx.send(Err(e.to_string())); return; }
            };
            let op = PrintOperation::new(&wv.inner());
            let settings = gtk::PrintSettings::new();
            // GTK's file printer is named by a translated string; ask GTK's own catalogue for it.
            settings.set_printer(gtk::glib::dgettext(Some("gtk30"), "Print to File").as_str());
            settings.set(gtk::PRINT_SETTINGS_OUTPUT_FILE_FORMAT, Some("pdf"));
            settings.set(gtk::PRINT_SETTINGS_OUTPUT_URI, Some(uri.as_str()));
            let paper = gtk::PaperSize::new_custom("officemini", "OfficeMini", w, h, gtk::Unit::Mm);
            settings.set_paper_size(&paper);
            settings.set_orientation(gtk::PageOrientation::Portrait);
            let setup = gtk::PageSetup::new();
            setup.set_paper_size(&paper);
            setup.set_orientation(gtk::PageOrientation::Portrait);
            for set in [gtk::PageSetup::set_top_margin, gtk::PageSetup::set_bottom_margin, gtk::PageSetup::set_left_margin, gtk::PageSetup::set_right_margin] {
                set(&setup, 0.0, gtk::Unit::Mm);
            }
            op.set_print_settings(&settings);
            op.set_page_setup(&setup);
            let fail_tx = tx.clone();
            op.connect_failed(move |_, e| { let _ = fail_tx.send(Err(e.to_string())); });
            op.connect_finished(move |_| {
                let _ = tx.send(Ok(()));   // after `failed` this is ignored: the receiver takes the first
                PDF_OP.with(|c| c.borrow_mut().take());
            });
            op.print();
            PDF_OP.with(|c| *c.borrow_mut() = Some(op));
        })
        .map_err(|e| e.to_string())
}

#[cfg(windows)]
fn start_pdf_export(window: &tauri::WebviewWindow, path: String, w: f64, h: f64, tx: std::sync::mpsc::Sender<Result<(), String>>) -> Result<(), String> {
    use webview2_com::Microsoft::Web::WebView2::Win32::{ICoreWebView2Environment6, ICoreWebView2_7, COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT};
    use webview2_com::PrintToPdfCompletedHandler;
    use windows::core::{Interface, HSTRING};
    window
        .with_webview(move |webview| unsafe {
            let run = || -> windows::core::Result<()> {
                let core: ICoreWebView2_7 = webview.controller().CoreWebView2()?.cast()?;
                let env: ICoreWebView2Environment6 = webview.environment().cast()?;
                let ps = env.CreatePrintSettings()?;
                ps.SetOrientation(COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT)?;
                ps.SetPageWidth(w / 25.4)?;    // inches
                ps.SetPageHeight(h / 25.4)?;
                ps.SetMarginTop(0.0)?;
                ps.SetMarginBottom(0.0)?;
                ps.SetMarginLeft(0.0)?;
                ps.SetMarginRight(0.0)?;
                ps.SetScaleFactor(1.0)?;
                ps.SetShouldPrintBackgrounds(true)?;
                ps.SetShouldPrintHeaderAndFooter(false)?;
                let done = tx.clone();
                let handler = PrintToPdfCompletedHandler::create(Box::new(move |hr, ok| {
                    let _ = done.send(match hr {
                        Ok(()) if ok => Ok(()),
                        Ok(()) => Err("the PDF could not be written".into()),
                        Err(e) => Err(e.message().to_string()),
                    });
                    Ok(())
                }));
                core.PrintToPdf(&HSTRING::from(path.as_str()), &ps, &handler)
            };
            if let Err(e) = run() { let _ = tx.send(Err(e.message().to_string())); }
        })
        .map_err(|e| e.to_string())
}

#[cfg(not(any(windows, target_os = "linux")))]
fn start_pdf_export(_window: &tauri::WebviewWindow, _path: String, _w: f64, _h: f64, _tx: std::sync::mpsc::Sender<Result<(), String>>) -> Result<(), String> {
    Err("unsupported".into())
}

/// The label of the focused window, or of any window when none has focus.
fn target_window(app: &AppHandle) -> Option<String> {
    let wins = app.webview_windows();
    wins.values()
        .find(|w| w.is_focused().unwrap_or(false))
        .or_else(|| wins.values().next())
        .map(|w| w.label().to_string())
}

/// macOS needs a native menu bar: WebKit only honours Cmd+C/V/X/A through the standard Edit
/// items, and the application menu carries Hide/Quit. Undo, Redo and Quit are routed to the
/// frontend (as `menu` events) so ProseMirror's history and the unsaved-changes prompt stay in
/// charge; the keyboard shortcuts themselves reach the page first and only fall through to the
/// menu when the page did not handle them. The document menus live in the page's own menubar.
#[cfg(target_os = "macos")]
fn install_macos_menu(app: &tauri::App) -> tauri::Result<()> {
    use tauri::menu::{Menu, MenuItem, PredefinedMenuItem, Submenu};
    let h = app.handle();
    let app_menu = Submenu::with_items(h, "OfficeMini", true, &[
        &PredefinedMenuItem::hide(h, None)?,
        &PredefinedMenuItem::hide_others(h, None)?,
        &PredefinedMenuItem::show_all(h, None)?,
        &PredefinedMenuItem::separator(h)?,
        &MenuItem::with_id(h, "quit", "Quit OfficeMini", true, Some("CmdOrCtrl+Q"))?,
    ])?;
    let edit = Submenu::with_items(h, "Edit", true, &[
        &MenuItem::with_id(h, "undo", "Undo", true, Some("CmdOrCtrl+Z"))?,
        &MenuItem::with_id(h, "redo", "Redo", true, Some("CmdOrCtrl+Shift+Z"))?,
        &PredefinedMenuItem::separator(h)?,
        &PredefinedMenuItem::cut(h, None)?,
        &PredefinedMenuItem::copy(h, None)?,
        &PredefinedMenuItem::paste(h, None)?,
        &PredefinedMenuItem::select_all(h, None)?,
    ])?;
    let window = Submenu::with_items(h, "Window", true, &[
        &PredefinedMenuItem::minimize(h, None)?,
        &PredefinedMenuItem::maximize(h, None)?,
        &PredefinedMenuItem::fullscreen(h, None)?,
        &PredefinedMenuItem::separator(h)?,
        &PredefinedMenuItem::close_window(h, None)?,
    ])?;
    app.set_menu(Menu::with_items(h, &[&app_menu, &edit, &window])?)?;
    Ok(())
}

/// Files opened through the OS (macOS `application:openURLs:`): queue them and poke the
/// focused window, which fetches them with `take_pending_opens`. A window that has not
/// finished loading picks them up from `cli_args` instead, so nothing is lost either way.
#[cfg(target_os = "macos")]
fn handle_opened(app: &AppHandle, urls: Vec<tauri::Url>) {
    use tauri::Emitter;
    let paths: Vec<String> = urls
        .iter()
        .filter_map(|u| u.to_file_path().ok())
        .map(|p| p.to_string_lossy().into_owned())
        .collect();
    if paths.is_empty() {
        return;
    }
    PENDING_OPENS.lock().unwrap_or_else(|e| e.into_inner()).extend(paths);
    match target_window(app) {
        Some(label) => {
            let _ = app.emit_to(label.as_str(), "open-files", ());
        }
        None => {
            // No window left (all closed): give the files a fresh one; it drains the queue.
            let _ = create_window(app, None);
        }
    }
}

fn url_encode(s: &str) -> String {
    let mut out = String::new();
    for b in s.bytes() {
        match b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'_' | b'.' | b'~' => out.push(b as char),
            _ => out.push_str(&format!("%{:02X}", b)),
        }
    }
    out
}

fn url_decode(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let Ok(v) = u8::from_str_radix(&s[i + 1..i + 3], 16) {
                out.push(v);
                i += 3;
                continue;
            }
        }
        if bytes[i] == b'+' {
            out.push(b' ');
        } else {
            out.push(bytes[i]);
        }
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// macOS: (re)build the native menu bar from the frontend's menu model. A no-op elsewhere, so the
/// in-window menu bar keeps working on Windows and Linux.
#[tauri::command]
fn set_app_menu(app: AppHandle, menus: serde_json::Value) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        macos_menu::set_app_menu(&app, &menus).map_err(|e| e.to_string())?;
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = (&app, &menus);
    }
    Ok(())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_process::init())
        .plugin(tauri_plugin_window_state::Builder::default().build())
        .plugin(tauri_plugin_decorum::init())
        .invoke_handler(tauri::generate_handler![
            read_file,
            write_file,
            read_text_file,
            file_exists,
            cli_args,
            open_window,
            load_settings,
            save_settings,
            open_external,
            recovery_dir,
            list_files,
            delete_file,
            file_mtime,
            css_px_per_inch,
            export_pdf,
            take_pending_opens,
            set_app_menu
        ])
        .on_window_event(|window, event| {
            if let tauri::WindowEvent::CloseRequested { .. } = event { close_in_any_case(window); }
        })
        .setup(|app| {
            // The first window is created from tauri.conf.json (hidden); the frontend
            // shows it once the document is rendered to avoid a white flash.
            if let Some(win) = app.get_webview_window("main") {
                let _ = win.create_overlay_titlebar();   // custom titlebar (see create_window)
                harden_webview(&win);
            }
            #[cfg(target_os = "macos")]
            install_macos_menu(app)?;
            Ok(())
        })
        .on_menu_event(|app, event| {
            use tauri::Emitter;
            // Native menu clicks route to the frontend as "menu-action" (see src/native-menu.ts).
            // Quit goes to every window so each prompts for unsaved changes; everything else goes to
            // the focused window, which runs the action for that document.
            let id = event.id().as_ref().to_string();
            if id == "quit" {
                let _ = app.emit("menu-action", id);
            } else if let Some(label) = target_window(app) {
                let _ = app.emit_to(label.as_str(), "menu-action", id);
            }
        })
        .build(tauri::generate_context!())
        .expect("error while building OfficeMini")
        .run(|_app, _event| {
            #[cfg(target_os = "macos")]
            if let tauri::RunEvent::Opened { urls } = _event {
                handle_opened(_app, urls);
            }
        });
}
