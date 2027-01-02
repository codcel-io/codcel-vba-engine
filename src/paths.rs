//! The members of `Scripting.FileSystemObject` that only work on a path's
//! text. Those that use files are in [`crate::live`], for macros.

use crate::convert::c_str;
use crate::error::{VbaError, VbaResult};
use crate::objects::{no_named, NO_SUCH_MEMBER, WRONG_ARGUMENTS};
use crate::variant::{Object, Variant};

/// `CreateObject("Scripting.FileSystemObject")`.
pub fn new_file_system() -> Variant {
    Variant::Object(Object::FileSystem)
}

/// The value a variable `As New FileSystemObject` has: after `Set fso = Nothing`, a new one where it is used.
pub fn or_new_file_system(value: Variant) -> Variant {
    if matches!(value, Variant::Object(Object::Nothing)) { new_file_system() } else { value }
}

fn is_separator(c: char) -> bool {
    c == '\\' || c == '/'
}

/// The drive (`C:`, `\\server\share`, or nothing) and the rest.
pub(crate) fn drive(path: &str) -> (&str, &str) {
    if let Some(network) = path.strip_prefix("\\\\") {
        let mut separators = network.match_indices(is_separator).map(|(at, _)| at + 2);
        let end = separators.nth(1).unwrap_or(path.len());
        return path.split_at(end);
    }
    match path.char_indices().nth(1) {
        Some((at, ':')) => path.split_at(at + 1),
        _ => path.split_at(0),
    }
}

fn file_name(path: &str) -> &str {
    let rest = drive(path).1.trim_end_matches(is_separator);
    rest.rsplit(is_separator).next().unwrap_or(rest)
}

fn parent_folder(path: &str) -> String {
    let (drive, rest) = drive(path);
    let rest = rest.trim_end_matches(is_separator);
    if rest.is_empty() {
        return String::new();
    }
    let Some(at) = rest.rfind(is_separator) else { return drive.to_string() };
    let folder = rest[..at].trim_end_matches(is_separator);
    // The root folder keeps its separator: `C:\`.
    let root = if folder.is_empty() && drive.ends_with(':') { &rest[..1] } else { "" };
    format!("{drive}{folder}{root}")
}

fn build(path: &str, name: &str) -> String {
    if path.is_empty() || name.is_empty() {
        return format!("{path}{name}");
    }
    match (path.ends_with(is_separator), name.starts_with(is_separator)) {
        (true, true) => format!("{path}{}", &name[1..]),
        (false, false) if !path.ends_with(':') => format!("{path}\\{name}"),
        _ => format!("{path}{name}"),
    }
}

pub(crate) fn call(member: &str, args: Vec<Variant>, named: Vec<(&str, Variant)>) -> VbaResult<Variant> {
    if crate::live::FILE_MEMBERS.contains(&member) {
        return crate::live::file_system(member, args, named);
    }
    no_named(&named)?;
    let texts = args.iter().map(|a| c_str(&a.default_value()).map(|s| s.to_string())).collect::<VbaResult<Vec<_>>>()?;
    let texts: Vec<&str> = texts.iter().map(String::as_str).collect();
    let found = match (member, texts.as_slice()) {
        ("buildpath", [path, name]) => build(path, name),
        ("getfilename", [path]) => file_name(path).to_string(),
        ("getbasename", [path]) => {
            let name = file_name(path);
            name.rsplit_once('.').map_or(name, |(base, _)| base).to_string()
        }
        ("getextensionname", [path]) => file_name(path).rsplit_once('.').map_or("", |(_, extension)| extension).to_string(),
        ("getparentfoldername", [path]) => parent_folder(path),
        ("getdrivename", [path]) => drive(path).0.to_string(),
        ("buildpath" | "getfilename" | "getbasename" | "getextensionname" | "getparentfoldername" | "getdrivename", _) => {
            return Err(VbaError::new(WRONG_ARGUMENTS));
        }
        _ => return Err(VbaError::new(NO_SUCH_MEMBER)),
    };
    Ok(Variant::from(found))
}
