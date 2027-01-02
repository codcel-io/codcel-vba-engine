//! The text files of a macro: `Open`, `Print #`, `Line Input #`, `Dir`, `Kill` and the others, and
//! `FileSystemObject` with its `TextStream`. They are only texts in memory: those the macro is given and those it
//! writes, which [`super::Outcome`] has. No file of the computer is read, written or looked for.
//!
//! A name without a drive is next to the workbook, as `ThisWorkbook.Path` is `.` in the converted code
//! where it only names a file. So is one in the folder the workbook is said to be in.
//! Folders aren't given: one is there when a file is in it or the macro made it, and writing to another makes it.

use super::calculation::on_book;
use super::LiveWorkbook;
use crate::convert::{c_lng, c_str};
use crate::error::{VbaError, VbaResult, INVALID_CALL, OBJECT_NOT_SET};
use crate::objects::{bind, required, NO_SUCH_MEMBER};
use crate::variant::{Object, Variant};
use std::collections::{BTreeMap, VecDeque};
use std::sync::{Arc, Mutex, PoisonError};

const BAD_NUMBER: i32 = 52;
const NOT_FOUND: i32 = 53;
const BAD_MODE: i32 = 54;
const ALREADY_OPEN: i32 = 55;
const EXISTS: i32 = 58;
const FULL: i32 = 61;
const PAST_END: i32 = 62;
const DENIED: i32 = 70;
const PATH_ACCESS: i32 = 75;

/// The longest text a file can have, in bytes: a macro that writes for ever mustn't fill the memory.
const LONGEST: usize = 256 << 20;
/// The width of the columns that a `,` in `Print #` goes to the next of.
const ZONE: usize = 14;
const DIRECTORY: i32 = 16;

/// A text file that a macro is given, or that it wrote, changed or deleted.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextFile {
    /// As the macro names it, without the workbook's own folder: `C:\Data\in.csv`, `out.txt`.
    pub path: String,
    /// `text`, or `deleted`.
    pub kind: String,
    pub text: String,
}

#[derive(Debug, Clone, Default)]
struct Entry {
    path: String,
    /// None once it is deleted.
    text: Option<String>,
    /// What it was given with; None for one that is new.
    saved: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Mode {
    Input,
    Output,
    Append,
}

#[derive(Debug)]
struct Handle {
    key: String,
    mode: Mode,
    /// The byte that is read next.
    at: usize,
    /// How many characters the line being written has.
    column: usize,
}

/// By path in lower case, as Windows finds them.
#[derive(Debug, Default)]
pub(super) struct Files {
    /// Where the workbook is, cleaned, when that was given.
    pub(super) folder: Option<String>,
    entries: BTreeMap<String, Entry>,
    folders: BTreeMap<String, String>,
    open: BTreeMap<i32, Handle>,
    /// What `Dir` without arguments gives next.
    listed: Option<VecDeque<String>>,
}

fn error(number: i32) -> VbaError {
    VbaError::new(number)
}

/// `path` without `.`, `..` and repeated separators.
pub(super) fn cleaned(path: &str) -> String {
    let path = path.replace('/', "\\");
    let (drive, rest) = crate::paths::drive(&path);
    let mut parts: Vec<&str> = Vec::new();
    for part in rest.split('\\') {
        match part {
            "" | "." => {}
            ".." => match parts.last() {
                // Above the workbook's folder, wherever that is.
                None | Some(&"..") if drive.is_empty() => parts.push(".."),
                _ => {
                    parts.pop();
                }
            },
            part => parts.push(part),
        }
    }
    let rest = parts.join("\\");
    match (drive.is_empty(), rest.is_empty()) {
        (true, _) => rest,
        (false, true) => drive.to_string(),
        (false, false) => format!("{drive}\\{rest}"),
    }
}

/// The folder a cleaned path is in, and its name there.
fn parted(path: &str) -> (&str, &str) {
    path.rsplit_once('\\').unwrap_or(("", path))
}

/// Whether `name` is like `pattern`, with its `*` and `?`, both in lower case.
fn is_like(name: &str, pattern: &str) -> bool {
    // `*.*` is every file, also one without a dot.
    if matches!(pattern, "*.*" | "*" | "") {
        return true;
    }
    let (name, pattern): (Vec<char>, Vec<char>) = (name.chars().collect(), pattern.chars().collect());
    let (mut n, mut p) = (0, 0);
    let mut back = None;
    while n < name.len() {
        if pattern.get(p) == Some(&'*') {
            back = Some((p, n));
            p += 1;
        } else if pattern.get(p).is_some_and(|c| *c == '?' || *c == name[n]) {
            (n, p) = (n + 1, p + 1);
        } else if let Some((star, from)) = back {
            back = Some((star, from + 1));
            (n, p) = (from + 1, star + 1);
        } else {
            return false;
        }
    }
    pattern[p..].iter().all(|c| *c == '*')
}

impl Files {
    /// `path` cleaned, and without the workbook's folder.
    fn cleaned(&self, path: &str) -> String {
        let Some(folder) = &self.folder else { return cleaned(path) };
        let is_whole = !crate::paths::drive(&path.replace('/', "\\")).0.is_empty();
        let path = if is_whole { cleaned(path) } else { cleaned(&format!("{folder}\\{path}")) };
        match path.get(..folder.len()).filter(|start| start.eq_ignore_ascii_case(folder) || start.to_lowercase() == folder.to_lowercase()) {
            Some(_) if path.len() == folder.len() => String::new(),
            Some(_) if path[folder.len()..].starts_with('\\') => path[folder.len() + 1..].to_string(),
            _ => path,
        }
    }

    fn add_folders_of(&mut self, path: &str) {
        let mut folder = parted(path).0;
        while !folder.is_empty() {
            self.folders.entry(folder.to_lowercase()).or_insert_with(|| folder.to_string());
            folder = parted(folder).0;
        }
    }

    fn text(&self, key: &str) -> Option<&String> {
        self.entries.get(key)?.text.as_ref()
    }

    fn is_folder(&self, key: &str) -> bool {
        key.is_empty() || key.ends_with(':') || self.folders.contains_key(key)
    }

    /// Gives a file this text, making it when there is none.
    fn put(&mut self, path: &str, text: String) {
        self.add_folders_of(path);
        let entry = self.entries.entry(path.to_lowercase()).or_default();
        if entry.text.is_none() {
            entry.path = path.to_string();
        }
        entry.text = Some(text);
    }

    fn append(&mut self, key: &str, text: &str) -> VbaResult<()> {
        let file = self.entries.get_mut(key).and_then(|entry| entry.text.as_mut()).ok_or_else(|| error(NOT_FOUND))?;
        if file.len() + text.len() > LONGEST {
            return Err(error(FULL));
        }
        file.push_str(text);
        Ok(())
    }

    fn is_open(&self, key: &str) -> bool {
        self.open.values().any(|handle| handle.key == key)
    }

    fn handle(&mut self, number: &Variant) -> VbaResult<&mut Handle> {
        self.open.get_mut(&file_number(number)?).ok_or_else(|| error(BAD_NUMBER))
    }

    /// The names of the files in the folder of `pattern` that are like its last part, with the folders there
    /// when `with_folders`.
    fn like(&self, pattern: &str, with_folders: bool) -> Vec<String> {
        // `C:\Data\`: everything in it.
        let whole = pattern.ends_with(['\\', '/']) || pattern.is_empty();
        let cleaned = self.cleaned(pattern).to_lowercase();
        if cleaned.is_empty() && !whole {
            // The workbook's folder itself, whose name may not be known.
            let name = self.folder.as_ref().map_or(".", |folder| parted(folder).1);
            return if with_folders { vec![name.to_string()] } else { Vec::new() };
        }
        let (folder, name) = if whole { (cleaned.as_str(), "*") } else { parted(&cleaned) };
        let files = self.entries.iter().filter(|(_, entry)| entry.text.is_some()).map(|(key, entry)| (key, &entry.path));
        let folders = self.folders.iter().filter(|_| with_folders);
        let here = files.chain(folders).filter(|(key, _)| {
            let (of, called) = parted(key);
            of == folder && is_like(called, name)
        });
        let mut found: Vec<String> = here.map(|(_, path)| parted(path).1.to_string()).collect();
        found.sort_by_key(|name| name.to_lowercase());
        if with_folders && matches!(name, "*" | "*.*") && self.is_folder(folder) {
            found.splice(0..0, [".".to_string(), "..".to_string()]);
        }
        found
    }

    /// As [`Files::like`], with the workbook itself, which is a file called `name`.
    fn listing(&self, pattern: &str, with_folders: bool, name: &str) -> Vec<String> {
        let mut found = self.like(pattern, with_folders);
        let whole = pattern.ends_with(['\\', '/']) || pattern.is_empty();
        let pattern = self.cleaned(pattern).to_lowercase();
        let (folder, like) = if whole { (pattern.as_str(), "*") } else { parted(&pattern) };
        if !name.is_empty() && folder.is_empty() && !like.is_empty() && is_like(&name.to_lowercase(), like) && !found.iter().any(|other| other.eq_ignore_ascii_case(name)) {
            let at = found.iter().position(|other| !other.starts_with('.') && other.to_lowercase() > name.to_lowercase()).unwrap_or(found.len());
            found.insert(at, name.to_string());
        }
        found
    }

    /// The files like `pattern`, by their keys; error 53 for none.
    fn matching(&self, pattern: &str) -> VbaResult<Vec<String>> {
        let folder = parted(&self.cleaned(pattern)).0.to_lowercase();
        let found = self.like(pattern, false);
        if found.is_empty() {
            return Err(error(NOT_FOUND));
        }
        Ok(found.into_iter().map(|name| joined(&folder, &name.to_lowercase())).collect())
    }

    fn delete(&mut self, key: &str) {
        if let Some(entry) = self.entries.get_mut(key) {
            entry.text = None;
        }
    }

    fn changed(&self) -> Vec<TextFile> {
        let changed = self.entries.values().filter(|entry| entry.text != entry.saved);
        changed
            .map(|entry| TextFile {
                path: entry.path.clone(),
                kind: if entry.text.is_some() { "text" } else { "deleted" }.to_string(),
                text: entry.text.clone().unwrap_or_default(),
            })
            .collect()
    }
}

fn joined(folder: &str, name: &str) -> String {
    if folder.is_empty() { name.to_string() } else { format!("{folder}\\{name}") }
}

/// From 1 to 511.
fn file_number(number: &Variant) -> VbaResult<i32> {
    Some(c_lng(number)?).filter(|n| (1..=511).contains(n)).ok_or_else(|| error(BAD_NUMBER))
}

fn text_of(value: &Variant) -> VbaResult<String> {
    c_str(value).map(|text| text.to_string())
}

/// [`Files::cleaned`] of the workbook the macro runs on.
fn here(path: &str) -> VbaResult<String> {
    with_files(|files| Ok(files.cleaned(path)))
}

/// Whether it is the workbook itself, by its key.
fn is_workbook(key: &str) -> bool {
    crate::settings::current(|s| !key.is_empty() && s.workbook.name.to_lowercase() == key)
}

fn path_of(value: &Variant) -> VbaResult<String> {
    let path = text_of(value)?;
    if path.trim().is_empty() {
        return Err(error(PATH_ACCESS));
    }
    if path.contains(['*', '?', '"', '<', '>', '|']) {
        return Err(error(BAD_NUMBER));
    }
    here(&path)
}

/// `text` as the file has it: a character that isn't in the ANSI code page becomes the nearest, or `?`.
fn ansi(text: &str) -> String {
    if text.is_ascii() {
        return text.to_string();
    }
    String::from_utf16_lossy(&text.encode_utf16().map(|unit| crate::ansi::to_unit(crate::ansi::from_unit(unit))).collect::<Vec<u16>>())
}

/// The next line from `at`, and where the one after it starts. `ends` at a line feed, or else at a carriage return.
fn line_from(text: &str, at: usize, ends: char) -> (String, usize) {
    let rest = text.get(at..).unwrap_or_default();
    let Some(end) = rest.find(ends) else { return (rest.to_string(), text.len()) };
    let line = &rest[..end];
    if ends == '\n' {
        return (line.strip_suffix('\r').unwrap_or(line).to_string(), at + end + 1);
    }
    let after = if rest[end + 1..].starts_with('\n') { 2 } else { 1 };
    (line.to_string(), at + end + after)
}

/// The next `count` characters from `at`, and where they end; None when there aren't so many.
fn characters(text: &str, at: usize, count: usize) -> Option<(String, usize)> {
    let rest = text.get(at..)?;
    let end = match rest.char_indices().nth(count) {
        Some((end, _)) => end,
        None if rest.chars().count() == count => rest.len(),
        None => return None,
    };
    Some((rest[..end].to_string(), at + end))
}

impl LiveWorkbook {
    /// Gives the macro these files, by their paths: a name without a drive is next to the workbook. Those of the kind
    /// `deleted`, which an earlier macro deleted, aren't there.
    pub fn give_files(&self, files: &[TextFile]) -> Result<(), String> {
        let mut state = self.state();
        for file in files {
            let path = state.files.cleaned(&file.path);
            if path.is_empty() {
                return Err(format!("The path of a file is {:?}, which names none", file.path));
            }
            match file.kind.as_str() {
                "text" => {
                    state.files.put(&path, file.text.clone());
                    if let Some(entry) = state.files.entries.get_mut(&path.to_lowercase()) {
                        entry.saved = Some(file.text.clone());
                    }
                }
                "deleted" => {
                    state.files.entries.remove(&path.to_lowercase());
                }
                kind => return Err(format!("The file {} has the type {kind}, not text or deleted", file.path)),
            }
        }
        Ok(())
    }

    /// The files the macro wrote, changed or deleted, by their paths.
    pub(super) fn changed_files(&self) -> Vec<TextFile> {
        self.state().files.changed()
    }
}

fn with_files<T>(f: impl FnOnce(&mut Files) -> VbaResult<T>) -> VbaResult<T> {
    // A function called from a cell has none.
    on_book(|book| f(&mut book.state().files)).unwrap_or_else(|| Err(error(PATH_ACCESS)))
}

/// A statement or function of VBA that uses files, by its name in lower case: `open` with the path, the mode and the
/// number. `print` and `write` have the number, then for each item what it is and its value.
pub fn file(name: &str, args: &[Variant]) -> VbaResult<Variant> {
    // A cell's value first: reading it uses the workbook that holds the files.
    let args: Vec<Variant> = args.iter().map(Variant::default_value).collect();
    let given = |at: usize| args.get(at).filter(|arg| !matches!(arg, Variant::Missing));
    let needed = |at: usize| given(at).ok_or_else(|| VbaError::new(crate::error::ARGUMENT_NOT_OPTIONAL));
    let nothing = |()| Variant::Empty;
    match name {
        "open" => open(needed(0)?, &text_of(needed(1)?)?, needed(2)?).map(nothing),
        "close" | "reset" => with_files(|files| {
            if args.is_empty() {
                files.open.clear();
            }
            for number in &args {
                files.open.remove(&c_lng(number)?);
            }
            Ok(Variant::Empty)
        }),
        "print" | "write" => write_items(name == "write", needed(0)?, &args[1..]).map(nothing),
        "line input" => read(needed(0)?, |text, at| (at < text.len()).then(|| line_from(text, at, '\r'))),
        "input" => {
            let count = usize::try_from(c_lng(needed(0)?)?).map_err(|_| error(INVALID_CALL))?;
            read(needed(1)?, |text, at| characters(text, at, count))
        }
        "eof" => with_files(|files| {
            let handle = files.handle(needed(0)?)?;
            let (key, at, mode) = (handle.key.clone(), handle.at, handle.mode);
            Ok(Variant::Boolean(mode != Mode::Input || files.text(&key).is_none_or(|text| at >= text.len())))
        }),
        "lof" => with_files(|files| {
            let key = files.handle(needed(0)?)?.key.clone();
            Ok(length(files.text(&key)))
        }),
        "filelen" => {
            let key = path_of(needed(0)?)?.to_lowercase();
            with_files(|files| files.text(&key).map(|text| length(Some(text))).ok_or_else(|| error(NOT_FOUND)))
        }
        "freefile" => {
            let from = match given(0).map(c_lng).transpose()? {
                None | Some(0) => 1,
                Some(1) => 256,
                Some(_) => return Err(error(INVALID_CALL)),
            };
            with_files(|files| (from..from + 255).find(|n| !files.open.contains_key(n)).map(|n| Variant::Integer(n as i16)).ok_or_else(|| error(67)))
        }
        "dir" => dir(given(0), given(1)),
        "kill" => {
            let pattern = text_of(needed(0)?)?;
            with_files(|files| {
                for key in files.matching(&pattern)? {
                    if files.is_open(&key) {
                        return Err(error(ALREADY_OPEN));
                    }
                    files.delete(&key);
                }
                Ok(Variant::Empty)
            })
        }
        "mkdir" => {
            let path = path_of(needed(0)?)?;
            with_files(|files| make_folder(files, &path, PATH_ACCESS)).map(nothing)
        }
        "filecopy" => {
            let (from, to) = (path_of(needed(0)?)?, path_of(needed(1)?)?);
            with_files(|files| {
                let text = files.text(&from.to_lowercase()).cloned().ok_or_else(|| error(NOT_FOUND))?;
                if files.open.values().any(|h| h.key == to.to_lowercase() || (h.key == from.to_lowercase() && h.mode != Mode::Input)) {
                    return Err(error(DENIED));
                }
                files.put(&to, text);
                Ok(Variant::Empty)
            })
        }
        "name" => {
            let (from, to) = (path_of(needed(0)?)?, path_of(needed(1)?)?);
            with_files(|files| rename(files, &from, &to)).map(nothing)
        }
        _ => Err(error(NO_SUCH_MEMBER)),
    }
}

fn length(text: Option<&String>) -> Variant {
    Variant::Long(i32::try_from(text.map_or(0, |text| text.chars().count())).unwrap_or(i32::MAX))
}

fn make_folder(files: &mut Files, path: &str, exists: i32) -> VbaResult<()> {
    let key = path.to_lowercase();
    if files.is_folder(&key) || files.text(&key).is_some() {
        return Err(error(exists));
    }
    files.add_folders_of(path);
    files.folders.insert(key, path.to_string());
    Ok(())
}

fn rename(files: &mut Files, from: &str, to: &str) -> VbaResult<()> {
    let (old, new) = (from.to_lowercase(), to.to_lowercase());
    let text = files.text(&old).cloned().ok_or_else(|| error(NOT_FOUND))?;
    if files.is_open(&old) {
        return Err(error(ALREADY_OPEN));
    }
    if files.text(&new).is_some() || files.is_folder(&new) {
        return Err(error(EXISTS));
    }
    files.delete(&old);
    files.put(to, text);
    Ok(())
}

fn open(path: &Variant, mode: &str, number: &Variant) -> VbaResult<()> {
    let number = file_number(number)?;
    let path = path_of(path)?;
    let key = path.to_lowercase();
    let mode = match mode {
        "input" => Mode::Input,
        "append" => Mode::Append,
        _ => Mode::Output,
    };
    with_files(|files| {
        if files.open.contains_key(&number) {
            return Err(error(ALREADY_OPEN));
        }
        if files.is_folder(&key) {
            return Err(error(PATH_ACCESS));
        }
        // Several can read a file at once.
        if files.open.values().any(|other| other.key == key && (mode, other.mode) != (Mode::Input, Mode::Input)) {
            return Err(error(ALREADY_OPEN));
        }
        match (mode, files.text(&key)) {
            (Mode::Input, None) => return Err(error(NOT_FOUND)),
            (Mode::Output, _) | (Mode::Append, None) => files.put(&path, String::new()),
            _ => {}
        }
        files.open.insert(number, Handle { key, mode, at: 0, column: 0 });
        Ok(())
    })
}

/// Reads from an open file with `take`, which gives the text and where the next starts; None past the end.
fn read(number: &Variant, take: impl FnOnce(&str, usize) -> Option<(String, usize)>) -> VbaResult<Variant> {
    with_files(|files| {
        let handle = files.handle(number)?;
        if handle.mode != Mode::Input {
            return Err(error(BAD_MODE));
        }
        let (key, at) = (handle.key.clone(), handle.at);
        let text = files.text(&key).ok_or_else(|| error(NOT_FOUND))?;
        let (found, next) = take(text, at).ok_or_else(|| error(PAST_END))?;
        files.handle(number)?.at = next;
        Ok(Variant::from(found))
    })
}

/// `value` as `Print #` writes it: a number has room for its sign before it and a space after it.
fn printed(value: &Variant) -> VbaResult<String> {
    let value = value.default_value();
    Ok(match &value {
        Variant::Null => "Null".to_string(),
        value if is_number(value) => {
            let text = text_of(value)?;
            if text.starts_with('-') { format!("{text} ") } else { format!(" {text} ") }
        }
        Variant::Date(_) => format!("{} ", text_of(&value)?),
        value => text_of(value)?,
    })
}

fn is_number(value: &Variant) -> bool {
    matches!(
        value,
        Variant::Byte(_) | Variant::Integer(_) | Variant::Long(_) | Variant::LongLong(_) | Variant::Single(_) | Variant::Double(_) | Variant::Currency(_) | Variant::Decimal(_)
    )
}

/// `value` as `Write #` writes it, the same in every locale.
fn written(value: &Variant) -> VbaResult<String> {
    let value = value.default_value();
    let number = |text: String| crate::text::with_sign_column(&text).trim_start().to_string();
    Ok(match &value {
        Variant::Empty => String::new(),
        Variant::Null => "#NULL#".to_string(),
        Variant::Boolean(b) => if *b { "#TRUE#" } else { "#FALSE#" }.to_string(),
        Variant::Error(code) => format!("#ERROR {code}#"),
        Variant::Missing => "#ERROR 448#".to_string(),
        Variant::Date(_) => {
            let pattern = if crate::convert::c_dbl(&value)?.fract() == 0.0 { "yyyy\\-mm\\-dd" } else { "yyyy\\-mm\\-dd hh\\:nn\\:ss" };
            format!("#{}#", text_of(&crate::format::format(&value, Some(&Variant::from(pattern)))?)?)
        }
        Variant::Single(n) => number(crate::text::single_to_text(*n)),
        Variant::Double(n) => number(crate::text::double_to_text(*n)),
        Variant::Currency(c) => number(c.to_text()),
        Variant::Decimal(d) => number(d.to_string()),
        value if is_number(value) => text_of(value)?,
        value => format!("\"{}\"", text_of(value)?.replace('"', "\"\"")),
    })
}

fn blanks(count: usize) -> VbaResult<String> {
    if count > LONGEST { Err(error(FULL)) } else { Ok(" ".repeat(count)) }
}

/// The items of a `Print #` or `Write #`: each has what it is, then its value.
fn write_items(is_write: bool, number: &Variant, items: &[Variant]) -> VbaResult<()> {
    let handle = |files: &mut Files| {
        let handle = files.handle(number)?;
        if handle.mode == Mode::Input { Err(error(BAD_MODE)) } else { Ok((handle.key.clone(), handle.column)) }
    };
    let (_, mut column) = with_files(handle)?;
    let mut out = String::new();
    let add = |out: &mut String, column: &mut usize, text: &str| {
        let text = ansi(text);
        *column = match text.rsplit_once(['\n', '\r']) {
            Some((_, last)) => last.chars().count(),
            None => *column + text.chars().count(),
        };
        out.push_str(&text);
    };
    for item in items.chunks(2) {
        if out.len() > LONGEST {
            return Err(error(FULL));
        }
        let value = item.get(1).unwrap_or(&Variant::Missing);
        match text_of(&item[0])?.as_str() {
            "value" if is_write => add(&mut out, &mut column, &written(value)?),
            "value" => add(&mut out, &mut column, &printed(value)?),
            "separator" if is_write => add(&mut out, &mut column, ","),
            "zone" => {
                let spaces = ZONE - column % ZONE;
                add(&mut out, &mut column, &blanks(spaces)?);
            }
            "spc" => add(&mut out, &mut column, &blanks(usize::try_from(c_lng(value)?).unwrap_or(0))?),
            "tab" => {
                // Columns count from 1. One that is passed is on the next line.
                let to = usize::try_from(c_lng(value)?).unwrap_or(0).saturating_sub(1);
                if to < column {
                    add(&mut out, &mut column, "\r\n");
                }
                let spaces = to - column;
                add(&mut out, &mut column, &blanks(spaces)?);
            }
            "end" => add(&mut out, &mut column, "\r\n"),
            _ => {}
        }
    }
    with_files(|files| {
        let (key, _) = handle(files)?;
        files.append(&key, &out)?;
        files.handle(number)?.column = column;
        Ok(())
    })
}

/// `Dir(pattern, attributes)`, or the next name without a pattern: error 5 after the last.
fn dir(pattern: Option<&Variant>, attributes: Option<&Variant>) -> VbaResult<Variant> {
    let pattern = pattern.map(text_of).transpose()?;
    let name = crate::settings::current(|s| s.workbook.name.clone());
    let with_folders = attributes.map(c_lng).transpose()?.is_some_and(|attributes| attributes & DIRECTORY != 0);
    with_files(|files| {
        let mut listed = match pattern {
            Some(pattern) => VecDeque::from(files.listing(&pattern, with_folders, &name)),
            None => files.listed.take().ok_or_else(|| error(INVALID_CALL))?,
        };
        let found = listed.pop_front();
        files.listed = found.is_some().then_some(listed);
        Ok(Variant::from(found.unwrap_or_default()))
    })
}

/// What `FileSystemObject.CreateTextFile` and `OpenTextFile` give.
#[derive(Clone)]
pub struct TextStream(Arc<Mutex<Stream>>);

struct Stream {
    key: String,
    mode: Mode,
    at: usize,
    unicode: bool,
    /// Not closed.
    is_open: bool,
}

impl std::fmt::Debug for TextStream {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("TextStream")
    }
}

impl PartialEq for TextStream {
    fn eq(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }
}

fn stream(key: String, mode: Mode, unicode: bool) -> Variant {
    Variant::Object(Object::TextStream(TextStream(Arc::new(Mutex::new(Stream { key, mode, at: 0, unicode, is_open: true })))))
}

impl TextStream {
    pub(crate) fn address(&self) -> usize {
        Arc::as_ptr(&self.0) as usize
    }

    pub(crate) fn call(&self, member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
        let params: &[&str] = match member {
            "read" | "skip" => &["Characters"],
            "write" | "writeline" => &["Text"],
            "writeblanklines" => &["Lines"],
            "readline" | "readall" | "skipline" | "close" | "atendofstream" | "atendofline" | "line" | "column" => &[],
            _ => return Err(error(NO_SUCH_MEMBER)),
        };
        let given = bind(params, args, named)?.pop().flatten();
        let needed = || given.clone().ok_or_else(|| VbaError::new(crate::objects::WRONG_ARGUMENTS));
        let mut stream = self.0.lock().unwrap_or_else(PoisonError::into_inner);
        if !stream.is_open {
            return if member == "close" { Ok(Variant::Empty) } else { Err(error(OBJECT_NOT_SET)) };
        }
        let count = || usize::try_from(c_lng(&needed()?)?).map_err(|_| error(INVALID_CALL));
        match member {
            "close" => {
                stream.is_open = false;
                Ok(Variant::Empty)
            }
            "write" => stream.write(&text_of(&needed()?)?),
            "writeline" => stream.write(&format!("{}\r\n", given.as_ref().map(text_of).transpose()?.unwrap_or_default())),
            "writeblanklines" => match count()? {
                lines if lines > LONGEST / 2 => Err(error(FULL)),
                lines => stream.write(&"\r\n".repeat(lines)),
            },
            "readline" => stream.read(|text, at| line_from(text, at, '\n')),
            "readall" => stream.read(|text, at| (text[at..].to_string(), text.len())),
            "skipline" => stream.read(|text, at| line_from(text, at, '\n')).map(|_| Variant::Empty),
            "read" | "skip" => {
                let count = count()?;
                let found = stream.read(|text, at| characters(text, at, count).unwrap_or_else(|| (text[at..].to_string(), text.len())))?;
                Ok(if member == "skip" { Variant::Empty } else { found })
            }
            _ => stream.place(member),
        }
    }
}

impl Stream {
    fn write(&mut self, text: &str) -> VbaResult<Variant> {
        if self.mode == Mode::Input {
            return Err(error(BAD_MODE));
        }
        // Unlike `Print #`, which writes the nearest character.
        if !self.unicode && !text.encode_utf16().all(crate::ansi::has_unit) {
            return Err(error(INVALID_CALL));
        }
        with_files(|files| files.append(&self.key, text)).map(|()| Variant::Empty)
    }

    fn read(&mut self, take: impl FnOnce(&str, usize) -> (String, usize)) -> VbaResult<Variant> {
        if self.mode != Mode::Input {
            return Err(error(BAD_MODE));
        }
        let (found, next) = with_files(|files| match files.text(&self.key) {
            Some(text) if self.at < text.len() && text.is_char_boundary(self.at) => Ok(take(text, self.at)),
            _ => Err(error(PAST_END)),
        })?;
        self.at = next;
        Ok(Variant::from(found))
    }

    /// Where it is in the file.
    fn place(&self, member: &str) -> VbaResult<Variant> {
        with_files(|files| {
            let text = files.text(&self.key).map(String::as_str).unwrap_or_default();
            let at = if self.mode == Mode::Input { self.at } else { text.len() };
            let (before, after) = (text.get(..at).unwrap_or(text), text.get(at..).unwrap_or_default());
            let count = |n: usize| Variant::Long(i32::try_from(n).unwrap_or(i32::MAX));
            Ok(match member {
                "atendofstream" => Variant::Boolean(after.is_empty()),
                "atendofline" => Variant::Boolean(after.is_empty() || after.starts_with(['\r', '\n'])),
                "line" => count(before.matches('\n').count() + 1),
                _ => count(before.rsplit('\n').next().unwrap_or_default().chars().count() + 1),
            })
        })
    }
}

/// The members of `FileSystemObject` that use files.
pub(crate) const FILE_MEMBERS: &[&str] =
    &["createtextfile", "opentextfile", "fileexists", "folderexists", "createfolder", "deletefile", "copyfile", "movefile"];

pub(crate) fn file_system(member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    let params: &[&str] = match member {
        "createtextfile" => &["FileName", "Overwrite", "Unicode"],
        "opentextfile" => &["FileName", "IOMode", "Create", "Format"],
        "fileexists" => &["FileSpec"],
        "folderexists" => &["FolderSpec"],
        "createfolder" => &["Path"],
        "deletefile" => &["FileSpec", "Force"],
        "copyfile" => &["Source", "Destination", "OverWriteFiles"],
        _ => &["Source", "Destination"],
    };
    let mut slots = bind(params, args, named)?;
    let first = text_of(&required(&mut slots[0])?)?;
    let path = here(&first)?;
    let key = path.to_lowercase();
    let flag = |slot: Option<&Option<Variant>>, otherwise: bool| slot.and_then(Option::as_ref).map_or(Ok(otherwise), |v| Ok(c_lng(v)? != 0));
    match member {
        "fileexists" => with_files(|files| Ok(Variant::Boolean(files.text(&key).is_some() || is_workbook(&key)))),
        "folderexists" => with_files(|files| Ok(Variant::Boolean(!first.is_empty() && files.is_folder(&key)))),
        // Its value would be a Folder, which isn't there: an error if the macro uses it.
        "createfolder" => with_files(|files| make_folder(files, &path, EXISTS)).map(|()| Variant::Object(Object::Nothing)),
        "createtextfile" => {
            let (overwrites, unicode) = (flag(slots.get(1), true)?, flag(slots.get(2), false)?);
            path_of(&Variant::from(first))?;
            with_files(|files| {
                if files.text(&key).is_some() && !overwrites {
                    return Err(error(EXISTS));
                }
                if files.is_open(&key) || files.is_folder(&key) {
                    return Err(error(DENIED));
                }
                files.put(&path, String::new());
                Ok(())
            })?;
            Ok(stream(key, Mode::Output, unicode))
        }
        "opentextfile" => {
            let mode = match slots[1].as_ref().map(c_lng).transpose()? {
                None | Some(1) => Mode::Input,
                Some(2) => Mode::Output,
                Some(8) => Mode::Append,
                Some(_) => return Err(error(INVALID_CALL)),
            };
            let creates = flag(slots.get(2), false)?;
            let unicode = slots[3].as_ref().map(c_lng).transpose()? == Some(-1);
            path_of(&Variant::from(first))?;
            with_files(|files| {
                if files.text(&key).is_none() && !creates {
                    return Err(error(NOT_FOUND));
                }
                if files.open.values().any(|other| other.key == key && (mode, other.mode) != (Mode::Input, Mode::Input)) {
                    return Err(error(DENIED));
                }
                if mode == Mode::Output || files.text(&key).is_none() {
                    files.put(&path, String::new());
                }
                Ok(())
            })?;
            Ok(stream(key, mode, unicode))
        }
        "deletefile" => with_files(|files| {
            for key in files.matching(&first)? {
                if files.is_open(&key) {
                    return Err(error(DENIED));
                }
                files.delete(&key);
            }
            Ok(Variant::Empty)
        }),
        _ => {
            let to = text_of(&required(&mut slots[1])?)?;
            let overwrites = flag(slots.get(2), true)?;
            with_files(|files| {
                // Into a folder: one that ends in a separator, or several files at once.
                let several = first.contains(['*', '?']);
                let into = several || to.ends_with(['\\', '/']);
                let target = files.cleaned(&to);
                if !into && files.is_folder(&target.to_lowercase()) {
                    return Err(error(if member == "copyfile" { DENIED } else { EXISTS }));
                }
                for key in files.matching(&first)? {
                    let from = files.entries.get(&key).map(|entry| entry.path.clone()).unwrap_or_default();
                    let to = if into { joined(&target, parted(&from).1) } else { target.clone() };
                    if member == "movefile" {
                        rename(files, &from, &to)?;
                        continue;
                    }
                    let text = files.text(&key).cloned().unwrap_or_default();
                    if files.text(&to.to_lowercase()).is_some() && !overwrites {
                        return Err(error(EXISTS));
                    }
                    if files.is_open(&to.to_lowercase()) {
                        return Err(error(DENIED));
                    }
                    files.put(&to, text);
                }
                Ok(Variant::Empty)
            })
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn paths_are_the_same_however_they_are_written() {
        for (path, clean) in [
            ("\\in.txt", "in.txt"), ("in.txt", "in.txt"), ("data//a.csv", "data\\a.csv"), ("C:\\Data\\..\\x.txt", "C:\\x.txt"),
            ("C:/Data/./x.txt", "C:\\Data\\x.txt"), ("\\\\server\\share\\x.txt", "\\\\server\\share\\x.txt"), ("..\\..\\x", "..\\..\\x"), ("a\\..\\..\\x", "..\\x"), ("C:\\..\\x", "C:\\x"), ("C:\\", "C:"),
        ] {
            assert_eq!(cleaned(path), clean, "{path}");
        }
    }

    #[test]
    fn patterns_match_as_windows_does() {
        for (name, pattern, matches) in [
            ("a.txt", "*.txt", true), ("a.txt", "*.*", true), ("readme", "*.*", true), ("a.txt", "?.txt", true), ("ab.txt", "?.txt", false),
            ("report 2026.csv", "rep*26*", true), ("a.txt", "*.csv", false), ("aab", "*ab", true),
        ] {
            assert_eq!(is_like(name, pattern), matches, "{name} {pattern}");
        }
    }

    #[test]
    fn a_function_called_from_a_cell_has_no_files() {
        assert_eq!(file("eof", &[Variant::Integer(1)]).unwrap_err().number, PATH_ACCESS);
    }
}
