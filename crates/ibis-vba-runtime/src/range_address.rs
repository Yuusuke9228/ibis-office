// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use super::*;
use crate::excel_calc::format_col_letters;

pub(super) const ARGS: [&str; 30] = [
    "arg1", "arg2", "arg3", "arg4", "arg5", "arg6", "arg7", "arg8", "arg9", "arg10", "arg11",
    "arg12", "arg13", "arg14", "arg15", "arg16", "arg17", "arg18", "arg19", "arg20", "arg21",
    "arg22", "arg23", "arg24", "arg25", "arg26", "arg27", "arg28", "arg29", "arg30",
];

impl ExcelHost {
    pub(super) fn intersect(&mut self, args: &[Value]) -> Result<Value, HostError> {
        if !(2..=30).contains(&args.len()) {
            return Err(HostError::new(450, "Expected 2 to 30 ranges"));
        }
        let mut area: Option<RangeRect> = None;
        for (i, v) in args.iter().enumerate() {
            if i >= 2 && matches!(v, Value::Missing) {
                continue;
            }
            let Some(Obj::Range {
                wb,
                sheet,
                r1,
                c1,
                r2,
                c2,
            }) = (match v {
                Value::Object(h) => self.get_obj(*h),
                _ => None,
            })
            else {
                return Err(HostError::new(13, "Expected Range"));
            };
            if let Some(a) = &mut area {
                if a.wb != wb || a.sheet != sheet {
                    return Err(HostError::new(1004, "Ranges are on different worksheets"));
                }
                a.r1 = a.r1.max(r1);
                a.r2 = a.r2.min(r2);
                a.c1 = a.c1.max(c1);
                a.c2 = a.c2.min(c2);
            } else {
                area = Some(RangeRect {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2,
                    c2,
                })
            }
        }
        let RangeRect {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        } = area.ok_or_else(|| HostError::new(449, "Expected Range"))?;
        if r1 > r2 || c1 > c2 {
            return Ok(Value::Nothing);
        }
        self.alloc(Obj::Range {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        })
    }

    pub(super) fn range_address(
        &self,
        RangeRect {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        }: RangeRect,
        args: &[Value],
    ) -> Result<Value, HostError> {
        if args.len() > 5 {
            return Err(HostError::new(450, "Too many Address arguments"));
        }
        let ra = args.first().is_none_or(value_truthy_default_true);
        let ca = args.get(1).is_none_or(value_truthy_default_true);
        let style = match args.get(2) {
            None | Some(Value::Missing) => 1,
            Some(v) => value_to_i32(v)?,
        };
        if !matches!(style, 1 | -4150) {
            return Err(HostError::new(1004, "Invalid reference style"));
        }
        let (base_r, base_c) = match args.get(4) {
            Some(Value::Object(h)) => match self.get_obj(*h) {
                Some(Obj::Range { r1, c1, .. }) => (r1, c1),
                _ => return Err(HostError::new(13, "Expected RelativeTo range")),
            },
            None | Some(Value::Missing) => (0, 0),
            _ => return Err(HostError::new(13, "Expected RelativeTo range")),
        };
        let axis = |letter: char, pos: u32, base: u32, absolute: bool| {
            if absolute {
                format!("{letter}{}", pos + 1)
            } else if pos == base {
                letter.to_string()
            } else {
                format!("{letter}[{}]", i64::from(pos) - i64::from(base))
            }
        };
        let rows = c1 == 0 && c2 == 16383;
        let cols = !rows && r1 == 0 && r2 == 1048575;
        let point = |r, c| {
            if style == 1 {
                if rows {
                    format!("{}{}", if ra { "$" } else { "" }, r + 1)
                } else if cols {
                    format!("{}{}", if ca { "$" } else { "" }, format_col_letters(c))
                } else {
                    format_a1(r, c, ra, ca)
                }
            } else {
                let mut s = String::new();
                if !cols {
                    s += &axis('R', r, base_r, ra)
                }
                if !rows {
                    s += &axis('C', c, base_c, ca)
                }
                s
            }
        };
        let mut text = String::new();
        if args.get(3).is_some_and(value_truthy) {
            let book = &self.workbooks[wb].name;
            let tab = self.sheet_name(wb, sheet);
            let prefix = format!("[{book}]{tab}");
            if book
                .chars()
                .chain(tab.chars())
                .all(|v| v.is_alphanumeric() || matches!(v, '_' | '.'))
            {
                text.push_str(&prefix)
            } else {
                text.push_str(&format!("'{}'", prefix.replace(char::from(39), "''")))
            }
            text.push('!');
        }
        text += &point(r1, c1);
        if (r1, c1) != (r2, c2) && !(style == -4150 && ((rows && r1 == r2) || (cols && c1 == c2))) {
            text.push(':');
            text += &point(r2, c2)
        }
        Ok(Value::Text(text))
    }
}

#[test]
fn excel_relative_external_and_intersection() {
    let sheet = SheetSnapshot {
        name: "O'Brien Data".into(),
        visible: -1,
        ..Default::default()
    };
    let mut host = ExcelHost::new(
        WorkbookSnapshot {
            name: "Book1".into(),
            sheets: vec![sheet],
            ..Default::default()
        },
        SandboxConfig::default(),
        IbisVbaHostVtable::none(),
    );
    let mut session=ibis_vba::parse_module(r#"Function Probe()
    Dim r As Range
    Set r = Range("B2:D4")
    Probe = r.Address(True,True,xlR1C1) & "|" & r.Address(False, False, xlR1C1)
    Probe = Probe & "|" & r.Address(False,False,xlR1C1,False,Range("B2"))
    Probe = Probe & "|" & r.Address(True,False,xlR1C1,False,Range("C3"))
    Probe = Probe & "|" & r.Address(External:=True) & "|" & r.EntireRow.Address & "|" & r.EntireColumn.Address
    Probe = Probe & "|" & Cells.Address & "|" & Cells.CountLarge
    Probe = Probe & "|" & Application.Intersect(Range("A1:C3"),r).Address
    If Intersect(Range("A1"),Range("C3")) Is Nothing Then Probe = Probe & "|empty"
End Function"#).unwrap().load().unwrap();
    assert_eq!(
        session
            .invoke_with_host("Probe", &[], &mut host)
            .unwrap()
            .value
            .text(),
        "R2C2:R4C4|R[1]C[1]:R[3]C[3]|RC:R[2]C[2]|R2C[-1]:R4C[1]|'[Book1]O''Brien Data'!$B$2:$D$4|$2:$4|$B:$D|$1:$1048576|17179869184|$B$2:$C$3|empty"
    );
}
