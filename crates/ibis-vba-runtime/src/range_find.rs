// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Search only populated cells. Rank relative to After rather than traversing a full sheet.
use super::*;

#[derive(Clone)]
pub(super) struct Search {
    pattern: Vec<Part>,
    whole: bool,
    columns: bool,
    case: bool,
    look_in: i32,
}

#[derive(Clone, Copy, PartialEq)]
enum Part {
    Star,
    Any,
    Char(char),
}

impl Search {
    fn compile(what: String, whole: bool) -> Vec<Part> {
        let mut result = vec![];
        if !whole {
            result.push(Part::Star);
        }
        let text = what;
        let mut chars = text.chars().peekable();
        while let Some(ch) = chars.next() {
            match ch {
                '~' if matches!(chars.peek(), Some('*' | '?' | '~')) => {
                    result.push(Part::Char(chars.next().unwrap()))
                }
                '?' => result.push(Part::Any),
                '*' => {
                    if result.last() != Some(&Part::Star) {
                        result.push(Part::Star)
                    }
                }
                c => result.push(Part::Char(c)),
            }
        }
        if !whole && result.last() != Some(&Part::Star) {
            result.push(Part::Star);
        }
        result
    }

    fn matches(&self, text: &str, budget: &mut usize) -> Result<bool, HostError> {
        Ok(self.prefix(text, true, budget)?.is_some())
    }

    fn prefix(
        &self,
        text: &str,
        require_end: bool,
        budget: &mut usize,
    ) -> Result<Option<usize>, HostError> {
        let mut chars = text.chars();
        let mut i = 0;
        let mut star = None;
        loop {
            *budget = budget
                .checked_sub(1)
                .ok_or_else(|| HostError::new(1004, "Search work limit"))?;
            let ch = chars.clone().next();
            match (self.pattern.get(i), ch) {
                (None, _) if ch.is_none() || !require_end => {
                    return Ok(Some(text.len() - chars.as_str().len()));
                }
                (Some(Part::Star), _) if i + 1 == self.pattern.len() => {
                    return Ok(Some(text.len()));
                }
                (Some(Part::Star), _) => {
                    i += 1;
                    star = Some((i, chars.clone()));
                }
                (Some(p), Some(c))
                    if *p == Part::Any
                        || *p == Part::Char(c)
                        || (!self.case
                            && matches!(p,Part::Char(l) if l.to_lowercase().eq(c.to_lowercase()))) =>
                {
                    i += 1;
                    chars.next();
                }
                _ => {
                    let Some((pos, last)) = &mut star else {
                        return Ok(None);
                    };
                    if last.next().is_none() {
                        return Ok(None);
                    }
                    i = *pos;
                    chars = last.clone();
                }
            }
        }
    }

    pub(super) fn replacement_pattern(what: String, case: bool, whole: bool) -> Self {
        Self {
            pattern: Self::compile(what, true),
            whole,
            case,
            columns: false,
            look_in: -4123,
        }
    }

    pub(super) fn replace(
        &self,
        mut text: &str,
        with: &str,
        budget: &mut usize,
    ) -> Result<Option<String>, HostError> {
        if self.pattern.is_empty() {
            return Ok(None);
        }
        let mut result = String::new();
        let mut changed = false;
        while !text.is_empty() {
            if let Some(n) = self.prefix(text, self.whole, budget)? {
                if n == 0 {
                    break;
                }
                if result.len().saturating_add(with.len()) > 131068 {
                    return Err(HostError::new(1004, "Replacement too long"));
                }
                result.push_str(with);
                changed = true;
                text = &text[n..];
            } else if self.whole {
                return Ok(None);
            } else {
                let ch = text.chars().next().unwrap();
                result.push(ch);
                text = &text[ch.len_utf8()..];
            }
        }
        if changed && result.encode_utf16().count() > 32767 {
            return Err(HostError::new(1004, "Replacement too long"));
        }
        Ok(changed.then_some(result))
    }
}

impl ExcelHost {
    pub(super) fn range_find(
        &mut self,
        rect: RangeRect,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let RangeRect {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        } = rect;
        let invalid = || HostError::new(1004, "Invalid range or Find argument");
        let arg = |i: usize| args.get(i).filter(|v| !matches!(v, Value::Missing));
        let option = |i, default| arg(i).map_or(Ok(default), |v| try_i32(v).ok_or_else(invalid));
        let initial = name == "find";
        if args.len() > if initial { 9 } else { 1 } {
            return Err(HostError::new(450, "Wrong number of arguments"));
        }
        let (ar, ac) = match arg(usize::from(initial)) {
            None => (r1, c1),
            Some(Value::Object(h)) => match self.get_obj(*h) {
                Some(Obj::Range {
                    wb: w,
                    sheet: s,
                    r1: r,
                    c1: c,
                    r2: y,
                    c2: x,
                }) if w == wb
                    && s == sheet
                    && r == y
                    && c == x
                    && (r1..=r2).contains(&r)
                    && (c1..=c2).contains(&c) =>
                {
                    (r, c)
                }
                _ => return Err(invalid()),
            },
            _ => return Err(invalid()),
        };
        let previous = if initial {
            let what = arg(0)
                .ok_or_else(|| HostError::new(449, "Range.Find requires What"))?
                .text();
            let last = self.search.as_ref();
            let look_in = option(2, last.map_or(-4123, |s| s.look_in))?;
            let at = option(3, last.map_or(2, |s| if s.whole { 1 } else { 2 }))?;
            let order = option(4, last.map_or(1, |s| if s.columns { 2 } else { 1 }))?;
            let direction = option(5, 1)?;
            if !matches!(look_in, -4123 | -4163 | -4144 | -4184)
                || ![at, order, direction].iter().all(|v| matches!(v, 1 | 2))
                || arg(7).is_some_and(value_truthy)
                || arg(8).is_some_and(value_truthy)
            {
                return Err(invalid());
            }
            let case = arg(6).is_some_and(value_truthy);
            self.search = Some(Search {
                pattern: Search::compile(what, at == 1),
                whole: at == 1,
                columns: order == 2,
                case,
                look_in,
            });
            direction == 2
        } else {
            name == "findprevious"
        };
        let Some(search) = &self.search else {
            return Ok(Some(Value::Nothing));
        };
        let rank = |r, c| if search.columns { (c, r) } else { (r, c) };
        let after = rank(ar, ac);
        let mut budget = 32_000_000;
        let mut best = None;
        for cell in &self.workbooks[wb].sheets[sheet].cells {
            let (r, c) = (cell.row, cell.col);
            if !(r1..=r2).contains(&r) || !(c1..=c2).contains(&c) {
                continue;
            }
            let text = match search.look_in {
                -4144 => cell.comment.clone(),
                -4184 => cell.threaded_comment.clone(),
                -4123 if cell.formula.is_some() => cell
                    .formula
                    .as_ref()
                    .map(|s| format!("={}", s.trim_start_matches('='))),
                _ if matches!(cell.value, CellValJson::Empty) => None,
                _ => Some(json_to_vba(&cell.value).text()),
            };
            let Some(text) = text else { continue };
            let (x, y) = rank(r, c);
            let key = if previous {
                ((x, y) >= after, !x, !y)
            } else {
                ((x, y) <= after, x, y)
            };
            if best.is_none_or(|(v, _, _)| key < v) && search.matches(&text, &mut budget)? {
                best = Some((key, r, c))
            }
        }
        Ok(Some(if let Some((_, r, c)) = best {
            self.alloc(Obj::Range {
                wb,
                sheet,
                r1: r,
                c1: c,
                r2: r,
                c2: c,
            })?
        } else {
            Value::Nothing
        }))
    }
}

#[test]
fn excel_find_wrap_order_and_escaped_pattern() {
    let mut sheet = SheetSnapshot {
        name: "Source".into(),
        visible: -1,
        ..Default::default()
    };
    for (row, col) in [(2, 0), (0, 2), (1, 1), (0, 0)] {
        sheet.cells.push(CellSnapshot {
            row,
            col,
            value: CellValJson::Text("ab*".into()),
            ..Default::default()
        });
    }
    sheet.cells.push(CellSnapshot {
        row: 2,
        col: 2,
        value: CellValJson::Number(4.),
        formula: Some("2+2".into()),
        ..Default::default()
    });
    let mut host = ExcelHost::new(
        WorkbookSnapshot {
            sheets: vec![sheet],
            ..Default::default()
        },
        SandboxConfig::default(),
        IbisVbaHostVtable::none(),
    );
    let mut session=ibis_vba::parse_module(r#"Function Locate()
    Dim r As Object, v As Object
    Set r = Range("A1:C3")
    Set v = r.Find(What:="a?~*", After:=Range("A1"), LookIn:=xlValues, LookAt:=xlWhole, SearchOrder:=xlByRows)
    Locate = v.Address & r.FindNext(v).Address & r.FindPrevious(v).Address
    Locate = Locate & r.Find("ab~*", SearchOrder:=xlByColumns).Address
    Locate = Locate & r.Find("ab~*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Address
    Locate = Locate & r.Find("=2+2", LookIn:=xlFormulas).Address & r.Find("4", LookIn:=xlValues).Address
End Function
Function InvalidAfter()
    Set InvalidAfter = Range("A1:B2").Find("ab", Range("C1"))
End Function"#).unwrap().load().unwrap();
    assert_eq!(
        session
            .invoke_with_host("Locate", &[], &mut host)
            .unwrap()
            .value
            .text(),
        "$C$1$B$2$A$1$A$3$A$3$C$3$C$3"
    );
    assert_eq!(
        session
            .invoke_with_host("InvalidAfter", &[], &mut host)
            .unwrap_err()
            .number,
        1004
    );
}

#[test]
fn excel_replace_wildcards() {
    for (what, expected) in [
        ("a*", "X"),
        ("*b", "XX?"),
        ("a?", "X X X?"),
        ("a~*", "ab X ab?"),
        ("a*b", "X X?"),
        ("*", "X"),
        ("?", "XXXXXXXXX"),
        ("~?", "ab a* abX"),
    ] {
        let pattern = Search::replacement_pattern(what.into(), false, false);
        assert_eq!(
            pattern
                .replace("ab a* ab?", "X", &mut 1000)
                .unwrap()
                .as_deref(),
            Some(expected),
            "{what}"
        );
    }
    let pat = Search::replacement_pattern("a?".into(), false, true);
    assert_eq!(pat.replace("A1A2", "x", &mut 100).unwrap(), None);
    assert_eq!(
        pat.replace("A日", "x", &mut 100).unwrap().as_deref(),
        Some("x")
    );
    assert!(pat.replace("ab", &"X".repeat(32768), &mut 100).is_err());
}
