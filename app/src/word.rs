//! Asks Microsoft Word where pages begin (Windows only).
//!
//! Word opens a private copy, places a bookmark at the start of every page and
//! saves that copy. The core does the rest, so Word runs once per document and
//! never edits anything.
//!
//! Unattended Word needs guard rails. A guard thread watches its process: a
//! hidden Word never shows a window, so a visible one is a question nobody can
//! answer. The guard then ends Word instead of waiting forever. The process is
//! also tied to a job object, so it cannot outlive this program.

use std::cell::Cell;
use std::collections::HashSet;
use std::mem::ManuallyDrop;
use std::path::Path;
use std::sync::atomic::{AtomicBool, AtomicU32, Ordering::SeqCst};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant};

use windows::Win32::Foundation::*;
use windows::Win32::System::Com::*;
use windows::Win32::System::Diagnostics::ToolHelp::*;
use windows::Win32::System::JobObjects::*;
use windows::Win32::System::Ole::DISPID_PROPERTYPUT;
use windows::Win32::System::Threading::*;
use windows::Win32::System::Variant::*;
use windows::Win32::UI::WindowsAndMessaging::*;
use windows::core::{BOOL, GUID, HRESULT, PCWSTR, w};
use wordsplitter_core::MARK;

use crate::{Cancel, log};

enum Fault {
    Cancelled,
    Failed(String),
}

type Answer<T> = Result<T, Fault>;

/// Word is busy and asks to be called again.
const BUSY: [HRESULT; 2] = [RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER];
const BUSY_LIMIT: Duration = Duration::from_secs(120);
const PAGES: i32 = 2; // wdStatisticPages, wdFormatDocumentDefault below
const DOCX: i32 = 16;
/// Documents with a password fail at once instead of asking for it.
const NO_PASSWORD: &str = "#wordsplitter-no-password#";

pub fn installed() -> bool {
    unsafe { CLSIDFromProgID(w!("Word.Application")) }.is_ok()
}

/// Writes a copy of `source` with page bookmarks to `target`. `merged` tells
/// that the document has tables with cells merged over several rows.
pub fn mark_pages(
    source: &Path,
    target: &Path,
    merged: bool,
    cancel: &Cancel,
) -> Result<(), String> {
    let _com = Apartment::enter();
    let result = Word::start(cancel).and_then(|word| {
        let result = word.mark_pages(source, target, merged);
        // A refused call may hide the true reason, which the guard knows.
        let blocked = word.guard.blocked.lock().unwrap().take();
        word.quit(result.is_ok());
        match blocked {
            Some(title) => Err(Fault::Failed(format!("Word showed a dialog: {title}"))),
            None => result,
        }
    });
    result.map_err(|fault| match fault {
        Fault::Cancelled => "cancelled".into(),
        Fault::Failed(why) => why,
    })
}

static BACKGROUND: Mutex<Vec<thread::JoinHandle<()>>> = Mutex::new(Vec::new());

/// Runs work that the end of this program waits for.
pub fn in_background(work: impl FnOnce() + Send + 'static) {
    let mut threads = BACKGROUND.lock().unwrap();
    threads.retain(|thread| !thread.is_finished());
    threads.push(thread::spawn(work));
}

/// Word needs seconds to leave after Quit. Nobody waits for that, except the
/// end of this program. A Word that takes longer is ended by the job object.
pub fn wait_until_closed() {
    let begun = Instant::now();
    while begun.elapsed() < Duration::from_secs(12)
        && BACKGROUND
            .lock()
            .unwrap()
            .iter()
            .any(|thread| !thread.is_finished())
    {
        thread::sleep(Duration::from_millis(50));
    }
}

struct Apartment;

impl Apartment {
    fn enter() -> Self {
        let _ = unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) };
        Apartment
    }
}

impl Drop for Apartment {
    fn drop(&mut self) {
        unsafe { CoUninitialize() }
    }
}

struct Word {
    app: Com,
    guard: Arc<Guard>,
    /// Options Word remembers for the user, with their original values.
    options: Cell<Vec<(&'static str, VARIANT)>>,
}

impl Word {
    fn start(cancel: &Cancel) -> Answer<Word> {
        let guard = Guard::watch(cancel.clone());
        let started: windows::core::Result<IDispatch> = unsafe {
            CLSIDFromProgID(w!("Word.Application"))
                .and_then(|class| CoCreateInstance(&class, None, CLSCTX_LOCAL_SERVER))
        };
        guard.started.store(true, SeqCst);
        let app = match started {
            Ok(object) => Com {
                object,
                guard: guard.clone(),
            },
            Err(error) => {
                guard.stop.store(true, SeqCst);
                let failed = Fault::Failed(format!("Word did not start: {error}"));
                return Err(if cancel.is_set() {
                    Fault::Cancelled
                } else {
                    failed
                });
            }
        };
        let word = Word {
            app,
            guard,
            options: Cell::default(),
        };
        match word.prepare() {
            Ok(()) => Ok(word),
            Err(fault) => {
                word.quit(false);
                Err(fault)
            }
        }
    }

    fn prepare(&self) -> Answer<()> {
        // A unique window title proves which process is ours.
        let title = format!("WordSplitter-{}", crate::files::unique());
        self.app.put("Caption", title.as_str())?;
        let wide: Vec<u16> = title.encode_utf16().chain([0]).collect();
        let mut pid = 0;
        if let Ok(window) = unsafe { FindWindowW(w!("OpusApp"), PCWSTR(wide.as_ptr())) } {
            unsafe { GetWindowThreadProcessId(window, Some(&mut pid)) };
        }
        if pid != 0 {
            self.guard.adopt(pid);
        }
        for (name, value) in [
            ("Visible", 0),
            ("DisplayAlerts", 0),
            ("ScreenUpdating", 0),
            ("AutomationSecurity", 3),
        ] {
            optional(self.app.put(name, value))?;
        }
        let Some(options) = optional(self.app.child("Options"))? else {
            return Ok(());
        };
        let mut saved = Vec::new();
        for name in [
            "WarnBeforeSavingPrintingSendingMarkup",
            "UpdateLinksAtOpen",
            "BackgroundSave",
        ] {
            if let Some(value) = optional(options.get(name))?
                && bool::try_from(&value) == Ok(true)
                && optional(options.put(name, false))?.is_some()
            {
                saved.push((name, value));
            }
        }
        self.options.set(saved);
        Ok(())
    }

    fn mark_pages(&self, source: &Path, target: &Path, merged: bool) -> Answer<()> {
        let path = |p: &Path| VARIANT::from(p.to_string_lossy().as_ref());
        let password = || VARIANT::from(NO_PASSWORD);
        let (yes, no, skip) = (|| VARIANT::from(true), || VARIANT::from(false), missing);
        // FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, four
        // passwords around Revert, Format, Encoding, Visible, OpenAndRepair,
        // DocumentDirection, NoEncodingDialog
        // Visible is left out: Word crashes in GoTo without a document window,
        // and the window stays hidden anyway because Word itself is.
        let document = self.app.child("Documents")?.call_child(
            "Open",
            &[
                path(source),
                no(),
                yes(),
                no(),
                password(),
                password(),
                no(),
                password(),
                password(),
                skip(),
                skip(),
                skip(),
                no(),
                skip(),
                yes(),
            ],
        )?;
        // Forms and restricted documents can neither be laid out again nor take
        // bookmarks while they are protected.
        let protection = number(&document.get("ProtectionType")?)?;
        if protection != -1 {
            document.call("Unprotect", &[])?;
        }
        // A document saved in Web Layout has a single endless page until it is
        // shown as it would be printed. View 3 is wdPrintView.
        if let Some(window) = optional(document.child("ActiveWindow"))? {
            optional(window.child("View").and_then(|view| view.put("Type", 3)))?;
        }
        let is_final =
            optional(document.get("Final"))?.is_some_and(|v| bool::try_from(&v) == Ok(true));
        if is_final {
            document.put("Final", false)?;
        }
        optional(document.call("Repaginate", &[]))?;
        let pages = number(&document.call("ComputeStatistics", &[PAGES.into()])?)?;

        let bookmarks = document.child("Bookmarks")?;
        for (page, start) in (2..).zip(page_starts(&document, pages, merged)?) {
            let range = document.call_child("Range", &[start.into(), start.into()])?;
            bookmarks.call(
                "Add",
                &[format!("{MARK}{page}").as_str().into(), range.object.into()],
            )?;
        }
        if is_final {
            // Setting Final would ask a question. This is how it is stored:
            // Name, LinkToContent, msoPropertyTypeBoolean, Value
            let mark = ["_MarkAsFinal".into(), no(), 2.into(), yes()];
            let properties = document.child("CustomDocumentProperties");
            optional(properties.and_then(|list| list.call("Add", &mark)))?;
        }
        if protection != -1 {
            document.call("Protect", &[protection.into(), yes()])?;
        }
        // FileName, FileFormat, LockComments, Password, AddToRecentFiles
        document.call(
            "SaveAs2",
            &[path(target), DOCX.into(), skip(), skip(), no()],
        )?;
        document.call("Close", &[0.into()])?;
        log!("Word marked {pages} pages.");
        Ok(())
    }

    fn quit(self, orderly: bool) {
        if orderly {
            if let Ok(options) = self.app.child("Options") {
                for (name, value) in self.options.take() {
                    let _ = options.put(name, value);
                }
            }
            // Without this Word may save its template for no reason.
            let _ = self
                .app
                .child("NormalTemplate")
                .and_then(|template| template.put("Saved", true));
            let _ = self.app.call("Quit", &[0.into()]);
        }
        let Word { app, guard, .. } = self;
        guard.stop.store(true, SeqCst);
        if !orderly {
            let pid = guard.pid.load(SeqCst);
            if pid == 0 {
                let _ = app.raw_call("Quit", DISPATCH_METHOD, &[0.into()]);
            }
            terminate(pid);
        }
        drop(app);
        in_background(move || {
            wait_for_exit(guard.pid.load(SeqCst), 10_000);
            drop(guard); // closes the job and with it a Word that hangs
        });
    }
}

/// Character positions where page 2, 3, … begin.
fn page_starts(document: &Com, pages: i32, merged: bool) -> Answer<Vec<i32>> {
    let mut starts = Vec::new();
    let (mut last, mut row) = (0, 1);
    for page in 2..=pages {
        // wdGoToPage, wdGoToAbsolute
        let place = document.call_child("GoTo", &[1.into(), 1.into(), page.into()])?;
        let mut start = number(&place.get("Start")?)?;
        let mut own = start > last;
        if merged
            && information(&place, WITHIN_TABLE)? != 0
            && let Some(found) = optional(first_in_table(document, &place, page, &mut row))?
        {
            (start, own) = (found, true);
        }
        // A page that holds nothing but endnotes has no start of its own. Word
        // then names the page before.
        starts.push(own.then_some(start));
        last = last.max(start);
    }
    let mut next = number(&document.child("Content")?.get("End")?)? - 1;
    for start in starts.iter_mut().rev() {
        next = *start.get_or_insert(next);
    }
    Ok(starts.into_iter().flatten().collect())
}

const PAGE: i32 = 3; // wdActiveEndPageNumber
const WITHIN_TABLE: i32 = 12;

fn information(range: &Com, kind: i32) -> Answer<i32> {
    number(&range.call("Information", &[kind.into()])?)
}

/// Where a page begins inside a table.
///
/// When the first cell on a page belongs to a merged cell, GoTo names the top
/// of that cell, which may be many rows and pages above. So the rows are asked.
/// `from` is the row where the search begins, and afterwards the row found.
fn first_in_table(document: &Com, place: &Com, page: i32, from: &mut i32) -> Answer<i32> {
    let table = place.child("Tables")?.call_child("Item", &[1.into()])?;
    let count = |name: &str| number(&table.child(name)?.get("Count")?);
    let (rows, columns) = (count("Rows")?, count("Columns")?);
    let page_at = |position: i32| {
        let range = document.call_child("Range", &[position.into(), position.into()])?;
        information(&range, PAGE)
    };
    // Cells hidden by a merged cell do not exist for Word.
    let cell = |row: i32, column: i32| -> Answer<Option<(i32, i32)>> {
        match table.call_child("Cell", &[row.into(), column.into()]) {
            Ok(cell) => {
                let range = cell.child("Range")?;
                Ok(Some((
                    number(&range.get("Start")?)?,
                    number(&range.get("End")?)? - 1,
                )))
            }
            Err(Fault::Cancelled) => Err(Fault::Cancelled),
            Err(Fault::Failed(_)) => Ok(None),
        }
    };
    let top = |row: i32| -> Answer<Option<i32>> {
        for column in 1..=columns {
            if let Some((start, _)) = cell(row, column)? {
                return Ok(Some(start));
            }
        }
        Ok(None)
    };
    let reached = |row: i32| -> Answer<bool> {
        Ok(match top(row)? {
            Some(start) => page_at(start)? >= page,
            None => false,
        })
    };
    // The first row that begins on this page or later.
    if *from > rows || reached(*from)? {
        *from = 1; // another table
    }
    let (mut low, mut step) = (*from, 1);
    let mut high = low;
    while high <= rows && !reached(high)? {
        low = high + 1;
        high += step;
        step *= 2;
    }
    high = high.min(rows + 1);
    while low < high {
        let middle = (low + high) / 2;
        if reached(middle)? {
            high = middle;
        } else {
            low = middle + 1;
        }
    }
    // The row above may run over the page end. A merged cell does not count:
    // its text runs on beside the rows below it.
    if low > 1 {
        for column in 1..=columns {
            if let Some((_, end)) = cell(low - 1, column)?
                && (low > rows || cell(low, column)?.is_some())
                && page_at(end)? >= page
            {
                *from = low - 1;
                return Ok(end);
            }
        }
    }
    *from = low;
    let start = if low > rows { None } else { top(low)? };
    start.ok_or_else(|| Fault::Failed(format!("page {page} begins in no row of its table")))
}

/// Turns a refusal of a single call into `None`. Cancelling still gets through.
fn optional<T>(answer: Answer<T>) -> Answer<Option<T>> {
    match answer {
        Ok(value) => Ok(Some(value)),
        Err(Fault::Cancelled) => Err(Fault::Cancelled),
        Err(Fault::Failed(why)) => {
            log!("Word refused an optional step: {why}");
            Ok(None)
        }
    }
}

fn number(value: &VARIANT) -> Answer<i32> {
    i32::try_from(value).map_err(|e| Fault::Failed(e.to_string()))
}

/// An argument that is left out.
fn missing() -> VARIANT {
    let mut value = VARIANT::default();
    unsafe {
        let inner = &mut *value.Anonymous.Anonymous;
        inner.vt = VT_ERROR;
        inner.Anonymous.scode = DISP_E_PARAMNOTFOUND.0;
    }
    value
}

/// A Word object. Calls go by name, so no type library has to match.
struct Com {
    object: IDispatch,
    guard: Arc<Guard>,
}

impl Com {
    fn get(&self, name: &str) -> Answer<VARIANT> {
        self.invoke(name, DISPATCH_PROPERTYGET, &[])
    }

    fn put(&self, name: &str, value: impl Into<VARIANT>) -> Answer<()> {
        self.invoke(name, DISPATCH_PROPERTYPUT, &[value.into()])
            .map(drop)
    }

    fn call(&self, name: &str, args: &[VARIANT]) -> Answer<VARIANT> {
        self.invoke(name, DISPATCH_METHOD | DISPATCH_PROPERTYGET, args)
    }

    fn child(&self, name: &str) -> Answer<Com> {
        self.call_child(name, &[])
    }

    fn call_child(&self, name: &str, args: &[VARIANT]) -> Answer<Com> {
        let value = self.call(name, args)?;
        let object = IDispatch::try_from(&value)
            .map_err(|_| Fault::Failed(format!("{name} returned no object")))?;
        Ok(Com {
            object,
            guard: self.guard.clone(),
        })
    }

    fn invoke(&self, name: &str, flags: DISPATCH_FLAGS, args: &[VARIANT]) -> Answer<VARIANT> {
        let begun = Instant::now();
        let mut pause = Duration::from_millis(50);
        loop {
            if self.guard.cancel.is_set() {
                return Err(Fault::Cancelled);
            }
            match self.raw_call(name, flags, args) {
                Err((code, _)) if BUSY.contains(&code) && begun.elapsed() < BUSY_LIMIT => {
                    thread::sleep(pause);
                    pause = (pause * 2).min(Duration::from_secs(1));
                }
                Err(_) if self.guard.cancel.is_set() => return Err(Fault::Cancelled),
                Err((_, why)) => return Err(Fault::Failed(format!("{name}: {why}"))),
                Ok(value) => return Ok(value),
            }
        }
    }

    fn raw_call(
        &self,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &[VARIANT],
    ) -> Result<VARIANT, (HRESULT, String)> {
        let plain = |error: windows::core::Error| (error.code(), error.message());
        let wide: Vec<u16> = name.encode_utf16().chain([0]).collect();
        let mut id = 0;
        unsafe {
            self.object
                .GetIDsOfNames(&GUID::zeroed(), &PCWSTR(wide.as_ptr()), 1, 0x400, &mut id)
        }
        .map_err(plain)?;
        let mut args: Vec<VARIANT> = args.iter().rev().cloned().collect();
        let mut named = DISPID_PROPERTYPUT;
        let is_put = flags == DISPATCH_PROPERTYPUT;
        let params = DISPPARAMS {
            rgvarg: args.as_mut_ptr(),
            rgdispidNamedArgs: if is_put {
                &mut named
            } else {
                std::ptr::null_mut()
            },
            cArgs: args.len() as u32,
            cNamedArgs: is_put as u32,
        };
        let mut value = VARIANT::default();
        let mut info = EXCEPINFO::default();
        let result = unsafe {
            self.object.Invoke(
                id,
                &GUID::zeroed(),
                0x400,
                flags,
                &params,
                Some(&mut value),
                Some(&mut info),
                None,
            )
        };
        // Taking the texts out frees them.
        let [why, _, _] = [info.bstrDescription, info.bstrSource, info.bstrHelpFile]
            .map(|field| ManuallyDrop::into_inner(field).display().to_string());
        match result {
            Ok(()) => Ok(value),
            Err(error) if error.code() == DISP_E_EXCEPTION => {
                let code = HRESULT(info.scode);
                Err((
                    code,
                    if why.is_empty() {
                        format!("{code:?}")
                    } else {
                        why
                    },
                ))
            }
            Err(error) => Err(plain(error)),
        }
    }
}

/// Watches one Word process from a thread of its own.
struct Guard {
    cancel: Cancel,
    pid: AtomicU32,
    /// Word answers calls. Ending it earlier makes Windows wait 30 seconds for
    /// a process that is gone.
    started: AtomicBool,
    stop: AtomicBool,
    blocked: Mutex<Option<String>>,
    /// Raw handle of the kill-on-close job.
    job: isize,
}

impl Guard {
    fn watch(cancel: Cancel) -> Arc<Guard> {
        let job = unsafe { CreateJobObjectW(None, PCWSTR::null()) }.unwrap_or_default();
        let mut limits = JOBOBJECT_EXTENDED_LIMIT_INFORMATION::default();
        limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        let size = size_of_val(&limits) as u32;
        let _ = unsafe {
            SetInformationJobObject(
                job,
                JobObjectExtendedLimitInformation,
                (&raw const limits).cast(),
                size,
            )
        };
        let guard = Arc::new(Guard {
            cancel,
            pid: AtomicU32::new(0),
            started: AtomicBool::new(false),
            stop: AtomicBool::new(false),
            blocked: Mutex::new(None),
            job: job.0 as isize,
        });
        let before: HashSet<u32> = automated_words().collect();
        let watched = guard.clone();
        thread::spawn(move || watched.run(before));
        guard
    }

    fn run(&self, before: HashSet<u32>) {
        const TICK: Duration = Duration::from_millis(100);
        let mut dialog_ticks = 0;
        while !self.stop.load(SeqCst) {
            let pid = self.pid.load(SeqCst);
            if pid == 0 {
                // Word is still starting. Finding it early means that even now
                // a cancel takes effect and a crash leaves nothing behind.
                let mut fresh = automated_words().filter(|pid| !before.contains(pid));
                if let (Some(pid), None) = (fresh.next(), fresh.next()) {
                    self.adopt(pid);
                }
            } else if self.cancel.is_set() && self.started.load(SeqCst) {
                terminate(pid);
            } else {
                match dialog_of(pid) {
                    None => dialog_ticks = 0,
                    Some(_) if dialog_ticks < 14 => dialog_ticks += 1,
                    Some(title) => {
                        log!("Word is blocked by a dialog: {title}");
                        *self.blocked.lock().unwrap() = Some(title);
                        terminate(pid);
                        return;
                    }
                }
            }
            thread::sleep(TICK);
        }
    }

    fn adopt(&self, pid: u32) {
        if self.pid.swap(pid, SeqCst) == pid {
            return;
        }
        unsafe {
            if let Ok(process) = OpenProcess(PROCESS_SET_QUOTA | PROCESS_TERMINATE, false, pid) {
                let _ = AssignProcessToJobObject(HANDLE(self.job as _), process);
                let _ = CloseHandle(process);
            }
        }
    }
}

impl Drop for Guard {
    fn drop(&mut self) {
        let _ = unsafe { CloseHandle(HANDLE(self.job as _)) };
    }
}

/// Text up to `length` or the first zero.
fn text(buffer: &[u16], length: usize) -> String {
    String::from_utf16_lossy(
        buffer
            .iter()
            .take(length)
            .take_while(|c| **c != 0)
            .copied()
            .collect::<Vec<_>>()
            .as_slice(),
    )
}

/// Word processes started through COM. Their parent is a service host, while a
/// Word the user opened has Explorer or another program as parent.
fn automated_words() -> impl Iterator<Item = u32> {
    let mut all = Vec::new();
    unsafe {
        if let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0) {
            let mut entry = PROCESSENTRY32W {
                dwSize: size_of::<PROCESSENTRY32W>() as u32,
                ..Default::default()
            };
            let mut more = Process32FirstW(snapshot, &mut entry).is_ok();
            while more {
                let name = text(&entry.szExeFile, usize::MAX).to_ascii_lowercase();
                all.push((entry.th32ProcessID, entry.th32ParentProcessID, name));
                more = Process32NextW(snapshot, &mut entry).is_ok();
            }
            let _ = CloseHandle(snapshot);
        }
    }
    let hosts: HashSet<u32> = all
        .iter()
        .filter(|(_, _, name)| name == "svchost.exe")
        .map(|(pid, ..)| *pid)
        .collect();
    all.into_iter()
        .filter(move |(_, parent, name)| name == "winword.exe" && hosts.contains(parent))
        .map(|(pid, ..)| pid)
}

/// Title of a visible window of this process that is not a document window.
/// Word sometimes shows its own main window by mistake. That one is hidden.
fn dialog_of(pid: u32) -> Option<String> {
    struct Search {
        pid: u32,
        found: Option<String>,
    }
    unsafe extern "system" fn visit(window: HWND, search: LPARAM) -> BOOL {
        let search = unsafe { &mut *(search.0 as *mut Search) };
        let mut owner = 0;
        let mut buffer = [0u16; 256];
        unsafe {
            GetWindowThreadProcessId(window, Some(&mut owner));
            if owner == search.pid && IsWindowVisible(window).as_bool() {
                let length = GetClassNameW(window, &mut buffer);
                let class = text(&buffer, length as usize);
                if class == "OpusApp" {
                    let _ = ShowWindowAsync(window, SW_HIDE);
                } else {
                    let length = GetWindowTextW(window, &mut buffer);
                    let title = text(&buffer, length as usize);
                    search.found = Some(if title.is_empty() { class } else { title });
                }
            }
        }
        true.into()
    }
    let mut search = Search { pid, found: None };
    let _ = unsafe { EnumWindows(Some(visit), LPARAM(&raw mut search as isize)) };
    search.found
}

fn terminate(pid: u32) {
    if pid == 0 {
        return;
    }
    unsafe {
        if let Ok(process) = OpenProcess(PROCESS_TERMINATE, false, pid) {
            let _ = TerminateProcess(process, 1);
            let _ = CloseHandle(process);
        }
    }
}

fn wait_for_exit(pid: u32, milliseconds: u32) {
    if pid == 0 {
        return;
    }
    unsafe {
        if let Ok(process) = OpenProcess(PROCESS_SYNCHRONIZE, false, pid) {
            WaitForSingleObject(process, milliseconds);
            let _ = CloseHandle(process);
        }
    }
}
