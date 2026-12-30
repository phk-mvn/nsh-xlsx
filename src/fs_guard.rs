use std::path::{Component, Path, PathBuf};

use nsh_core::prelude::*;

use crate::error::XlsxError;

/// Resolves an NSH path (including `${appData}`, `${appCache}`, `${home}`, `${documents}`)
/// and verifies it against `capabilities.fs.read` or `capabilities.fs.write`.
pub fn authorize_path(sys: &System, raw_path: &str, write: bool) -> Result<PathBuf, XlsxError> {
    if raw_path.is_empty() || raw_path.contains('\0') {
        return Err(XlsxError::InvalidArgument(
            "file path cannot be empty or contain NUL bytes".into(),
        ));
    }

    if !nsh_core::access::native_files(sys.os) {
        return Err(XlsxError::Unsupported(
            "native filesystem is unavailable on this platform; use *Bytes methods instead".into(),
        ));
    }

    let declared_roots = if write {
        &sys.access.declared.fs.write
    } else {
        &sys.access.declared.fs.read
    };

    if declared_roots.is_empty() {
        let cap_name = if write {
            "capabilities.fs.write"
        } else {
            "capabilities.fs.read"
        };
        return Err(XlsxError::AccessDenied(format!(
            "path '{raw_path}' is not permitted under {cap_name}"
        )));
    }

    let data_dir = sys.data_dir.clone().unwrap_or_default();
    let requested = expand_requested_path(sys, raw_path, &data_dir)?;

    let resolve_pair = |root_pattern: &str| -> Option<(PathBuf, PathBuf)> {
        let trimmed = root_pattern.trim_end_matches("/**").trim_end_matches("\\**");
        let root = sys.paths.resolve_root(trimmed, &data_dir).ok()?;
        let lex = lexical_clean(&root);
        let real = canonicalize_with_ancestor(&lex);
        Some((lex, real))
    };

    let host_roots: Option<Vec<(PathBuf, PathBuf)>> = sys.access.granted.as_ref().map(|host| {
        let grants = if write { &host.fs.write } else { &host.fs.read };
        grants.iter().filter_map(|r| resolve_pair(r)).collect()
    });

    for root_raw in declared_roots {
        let Some((lex_root, real_root)) = resolve_pair(root_raw) else {
            continue;
        };

        let candidate_lex = if requested.is_absolute() || requested.has_root() {
            lexical_clean(&requested)
        } else {
            lexical_clean(&lex_root.join(&requested))
        };

        if !is_within_root(&candidate_lex, &lex_root) {
            continue;
        }

        let candidate_real = canonicalize_with_ancestor(&candidate_lex);
        if !is_within_root(&candidate_real, &real_root) {
            continue;
        }

        if let Some(ref granted) = host_roots {
            let host_allowed = granted.iter().any(|(h_lex, h_real)| {
                is_within_root(&candidate_lex, h_lex) && is_within_root(&candidate_real, h_real)
            });
            if !host_allowed {
                continue;
            }
        }

        return Ok(candidate_lex);
    }

    let cap_name = if write {
        "capabilities.fs.write"
    } else {
        "capabilities.fs.read"
    };
    Err(XlsxError::AccessDenied(format!(
        "path '{raw_path}' is not permitted under {cap_name}"
    )))
}

fn expand_requested_path(sys: &System, raw: &str, data_dir: &Path) -> Result<PathBuf, XlsxError> {
    if !raw.starts_with("${") {
        return Ok(PathBuf::from(raw));
    }

    if let Ok(resolved) = sys.paths.resolve_root(raw, data_dir) {
        return Ok(resolved);
    }

    if let Some(end_brace) = raw.find('}') {
        let (head, rest) = raw.split_at(end_brace + 1);
        let root = sys.paths.resolve_root(head, data_dir).map_err(|_| {
            XlsxError::InvalidArgument(format!("unknown path placeholder in '{raw}'"))
        })?;
        let tail = rest.trim_start_matches(['/', '\\']);
        if tail.is_empty() {
            Ok(root)
        } else {
            Ok(root.join(tail))
        }
    } else {
        Err(XlsxError::InvalidArgument(format!(
            "malformed path placeholder in '{raw}'"
        )))
    }
}

/// Normalizes `.` and `..` components purely lexically without touching the filesystem.
pub fn lexical_clean(path: &Path) -> PathBuf {
    let mut out = PathBuf::new();
    for component in path.components() {
        match component {
            Component::Prefix(_) | Component::RootDir => out.push(component.as_os_str()),
            Component::CurDir => {}
            Component::ParentDir => {
                if matches!(out.components().next_back(), Some(Component::Normal(_))) {
                    out.pop();
                } else if !path.has_root() {
                    out.push(component.as_os_str());
                }
            }
            Component::Normal(part) => out.push(part),
        }
    }
    out
}

/// Canonicalizes the deepest existing ancestor of `path` and re-attaches remaining tail segments.
fn canonicalize_with_ancestor(path: &Path) -> PathBuf {
    let mut current = path.to_path_buf();
    let mut tail = Vec::new();

    loop {
        if let Ok(real) = nsh_core::access::canonicalize(&current) {
            let mut result = real;
            for part in tail.into_iter().rev() {
                result.push(part);
            }
            return result;
        }
        match current.file_name() {
            Some(name) => {
                tail.push(name.to_os_string());
                if !current.pop() {
                    break;
                }
            }
            None => break,
        }
    }

    path.to_path_buf()
}

/// Returns `true` if `candidate` lies inside or equals `root` (component-wise).
pub fn is_within_root(candidate: &Path, root: &Path) -> bool {
    let c_norm = strip_windows_verbatim(candidate);
    let r_norm = strip_windows_verbatim(root);
    c_norm.starts_with(r_norm)
}

fn strip_windows_verbatim(path: &Path) -> &Path {
    #[cfg(windows)]
    {
        if let Some(s) = path.to_str()
            && let Some(stripped) = s.strip_prefix(r"\\?\")
        {
            return Path::new(stripped);
        }
    }
    path
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lexical_clean_resolves_dots_and_blocks_root_escape() {
        let p = lexical_clean(Path::new("/data/reports/../2026/./out.xlsx"));
        assert_eq!(p, PathBuf::from("/data/2026/out.xlsx"));

        let escaped = lexical_clean(Path::new("/data/../../etc/passwd"));
        assert_eq!(escaped, PathBuf::from("/etc/passwd"));
    }

    #[test]
    fn root_containment_respects_path_boundaries() {
        assert!(is_within_root(
            Path::new("/app/data/sub/file.xlsx"),
            Path::new("/app/data")
        ));
        assert!(!is_within_root(
            Path::new("/app/data-other/file.xlsx"),
            Path::new("/app/data")
        ));
    }
}