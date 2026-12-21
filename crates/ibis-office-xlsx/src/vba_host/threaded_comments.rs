// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellRange, Command, SheetCommand, SlideId, ThreadedComment};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_CELL_TEXT_BYTES, MAX_CELL_WRITES, MAX_RANGE_OBJECTS, RangeView,
    WorksheetHost, XL_CREATOR_CODE, address_flag, corners, excel_index, range_geometry_argument,
    range_notes::{note_string, utf16_byte_offset},
};

const BASE: u64 = 1 << 42;

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct ThreadKey {
    worksheet: SlideId,
    id: String,
}

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct PostKey {
    thread: ThreadKey,
    index: usize,
}

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Collection {
    Worksheet(SlideId),
    Replies(PostKey),
}

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum ThreadObject {
    Collection(Collection),
    Post(PostKey),
    Author(PostKey),
}

impl ThreadObject {
    pub(super) fn class(&self) -> &'static str {
        match self {
            Self::Collection(_) => "CommentsThreaded",
            Self::Post(_) => "CommentThreaded",
            Self::Author(_) => "Author",
        }
    }
}

#[derive(Default)]
pub(super) struct ThreadObjects {
    objects: Vec<ThreadObject>,
    handles: BTreeMap<ThreadObject, ObjectHandle>,
}

impl ThreadObjects {
    pub(super) fn get(&self, handle: ObjectHandle) -> Option<&ThreadObject> {
        self.objects
            .get(usize::try_from(handle.0.checked_sub(BASE)?).ok()?)
    }

    fn register(&mut self, object: ThreadObject) -> Result<Value, HostError> {
        if let Some(handle) = self.handles.get(&object) {
            return Ok(Value::Object(*handle));
        }
        if self.objects.len() >= MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA threaded comment object limit exceeded",
            ));
        }
        let handle = ObjectHandle(BASE + self.objects.len() as u64);
        self.objects.push(object.clone());
        self.handles.insert(object, handle);
        Ok(Value::Object(handle))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn range_threaded_comment(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
    ) -> Result<Option<Value>, HostError> {
        let thread = self
            .sheet(worksheet)?
            .threads
            .iter()
            .find(|thread| (thread.row, thread.column) == (area.first_row, area.first_column));
        let Some(thread) = thread else {
            return Ok(Some(Value::Nothing));
        };
        let post = top_post(worksheet, thread)?;
        self.register_thread_post(post).map(Some)
    }

    pub(super) fn worksheet_threaded_comments(
        &mut self,
        worksheet: SlideId,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        self.thread_collection(Collection::Worksheet(worksheet), args)
    }

    fn thread_collection(
        &mut self,
        scope: Collection,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if args.is_empty() {
            self.ranges
                .threads
                .register(ThreadObject::Collection(scope))
                .map(Some)
        } else {
            self.thread_collection_member(scope, "item", args)
        }
    }

    pub(super) fn threaded_comment_member(
        &mut self,
        object: ThreadObject,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match object {
            ThreadObject::Collection(scope) => self.thread_collection_member(scope, name, args),
            ThreadObject::Post(key) => self.thread_post_member(key, name, args),
            ThreadObject::Author(key) => self.thread_author_member(key, name, args),
        }
    }

    pub(super) fn enumerate_thread_collection(
        &mut self,
        scope: Collection,
    ) -> Result<Option<Vec<Value>>, HostError> {
        self.thread_collection_members(&scope)?
            .into_iter()
            .map(|post| self.register_thread_post(post))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    fn thread_collection_member(
        &mut self,
        scope: Collection,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match (name, args) {
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "CommentsThreaded.Item requires Index"))
            }
            ("item", [index]) => {
                let index = excel_index(index, i32::MAX as u32)?;
                let post = self
                    .thread_collection_members(&scope)?
                    .into_iter()
                    .nth(index as usize)
                    .ok_or_else(|| {
                        HostError::new(1004, "CommentsThreaded index is out of range")
                    })?;
                self.register_thread_post(post).map(Some)
            }
            ("count", []) => Ok(Some(Value::Long(
                self.thread_collection_members(&scope)?.len() as i32,
            ))),
            ("parent", []) => match scope {
                Collection::Worksheet(worksheet) => {
                    Ok(Some(Value::Object(self.worksheet_object(worksheet))))
                }
                Collection::Replies(post) => self.register_thread_post(post).map(Some),
            },
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("item" | "count" | "parent" | "application" | "creator", _) => Err(HostError::new(
                450,
                "Wrong number of CommentsThreaded arguments",
            )),
            _ => Ok(None),
        }
    }

    fn thread_collection_members(&self, scope: &Collection) -> Result<Vec<PostKey>, HostError> {
        let too_many = || HostError::new(28, "Too many threaded comments");
        match scope {
            Collection::Worksheet(worksheet) => {
                let threads = &self.sheet(*worksheet)?.threads;
                if threads.len() > MAX_RANGE_OBJECTS {
                    return Err(too_many());
                }
                threads
                    .iter()
                    .map(|thread| top_post(*worksheet, thread))
                    .collect()
            }
            Collection::Replies(parent) => {
                let thread = self.find_thread(&parent.thread)?;
                if parent.index >= thread.posts.len() {
                    return Err(missing_thread());
                }
                if parent.index != 0 {
                    return Ok(Vec::new());
                }
                if thread.posts.len() > MAX_RANGE_OBJECTS {
                    return Err(too_many());
                }
                let mut replies: Vec<_> = (1..thread.posts.len()).collect();
                replies.sort_by_key(|&index| &thread.posts[index].date);
                Ok(replies
                    .into_iter()
                    .map(|index| PostKey {
                        thread: parent.thread.clone(),
                        index,
                    })
                    .collect())
            }
        }
    }

    fn thread_post_member(
        &mut self,
        key: PostKey,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let thread = self.find_thread(&key.thread)?;
        thread.posts.get(key.index).ok_or_else(missing_thread)?;
        match (name, args) {
            ("text", args) if args.len() <= 3 => self.thread_post_text(key, args).map(Some),
            ("replies", args) => self.thread_collection(Collection::Replies(key), args),
            ("delete", []) => self.delete_thread_post(key).map(Some),
            ("author", []) => self
                .ranges
                .threads
                .register(ThreadObject::Author(key))
                .map(Some),
            ("parent", []) if key.index != 0 => self
                .register_thread_post(PostKey {
                    thread: key.thread,
                    index: 0,
                })
                .map(Some),
            ("parent", []) => self.register_range(
                key.thread.worksheet,
                Arc::from([corners(
                    thread.row,
                    thread.column,
                    thread.row,
                    thread.column,
                )]),
                RangeView::Cells,
            ),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("text" | "delete" | "author" | "parent" | "application" | "creator", _) => Err(
                HostError::new(450, "Wrong number of CommentThreaded arguments"),
            ),
            _ => Ok(None),
        }
    }

    fn thread_post_text(&mut self, key: PostKey, args: &[Value]) -> Result<Value, HostError> {
        let thread = self.find_thread(&key.thread)?;
        let post = thread.posts.get(key.index).ok_or_else(missing_thread)?;
        let Some(replacement) = note_string(args.first())? else {
            return Ok(Value::Text(post.text.clone()));
        };
        let overwrite = address_flag(args.get(2), true)?;
        let start = range_geometry_argument(args.get(1))?;
        if start.is_some_and(|position| position < 1) {
            return Err(HostError::new(1004, "Invalid CommentThreaded.Text start"));
        }
        let result = if start.is_none() && overwrite {
            replacement.to_owned()
        } else {
            let units = post.text.encode_utf16().count();
            let start = (start.unwrap_or(1) as usize - 1).min(units);
            let end = if overwrite {
                start
                    .saturating_add(replacement.encode_utf16().count())
                    .min(units)
            } else {
                start
            };
            let mut text = post.text.clone();
            let bytes = utf16_byte_offset(&text, start)?..utf16_byte_offset(&text, end)?;
            text.replace_range(bytes, replacement);
            text
        };
        if result == post.text {
            return Ok(Value::Text(result));
        }
        let worksheet = key.thread.worksheet;
        let sheet = self.sheet(worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.objects)
            || sheet.comment_at(thread.row, thread.column).is_some()
        {
            return Err(HostError::new(
                1004,
                "The worksheet cannot safely edit this threaded comment",
            ));
        }
        if self.writes == MAX_CELL_WRITES || result.len() > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(
                28,
                "VBA threaded comment write limit exceeded",
            ));
        }
        let source = self.ranges.workbook_source.as_ref().ok_or_else(|| {
            HostError::new(
                1004,
                "Threaded comment edits require the original workbook package",
            )
        })?;
        let mut updated = sheet.threads.clone();
        let target = updated
            .iter_mut()
            .find(|thread| thread.id == key.thread.id)
            .and_then(|thread| thread.posts.get_mut(key.index))
            .ok_or_else(missing_thread)?;
        target.text.clone_from(&result);
        source
            .verify_threaded_comment_update(worksheet, &updated, &sheet.comments, sheet)
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        let command = Command::Sheet(SheetCommand::SetThreadedCommentText {
            sheet: worksheet,
            thread_id: key.thread.id,
            post: key.index,
            expected: post.clone(),
            text: result.clone(),
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        self.text_bytes += result.len();
        Ok(Value::Text(result))
    }

    fn delete_thread_post(&mut self, key: PostKey) -> Result<Value, HostError> {
        if key.index != 0 {
            return Err(HostError::new(
                1004,
                "Deleting individual threaded replies is unavailable",
            ));
        }
        let thread = self.find_thread(&key.thread)?;
        let worksheet = key.thread.worksheet;
        let sheet = self.sheet(worksheet)?;
        if sheet
            .protection
            .as_ref()
            .is_some_and(|protection| !protection.allowed.objects)
        {
            return Err(HostError::new(
                1004,
                "The worksheet cannot safely delete this threaded comment",
            ));
        }
        let placeholder = sheet.comment_at(thread.row, thread.column);
        if placeholder.is_some_and(|note| !thread.matches_legacy_placeholder(note)) {
            return Err(HostError::new(
                1004,
                "The cell has an unrelated legacy note",
            ));
        }
        if self.writes == MAX_CELL_WRITES {
            return Err(HostError::new(
                28,
                "VBA threaded comment write limit exceeded",
            ));
        }
        let source = self.ranges.workbook_source.as_ref().ok_or_else(|| {
            HostError::new(
                1004,
                "Threaded comment edits require the original workbook package",
            )
        })?;
        let updated = sheet
            .threads
            .iter()
            .filter(|candidate| candidate.id != key.thread.id)
            .cloned()
            .collect::<Vec<_>>();
        let notes = sheet
            .comments
            .iter()
            .filter(|&note| Some(note) != placeholder)
            .cloned()
            .collect::<Vec<_>>();
        source
            .verify_threaded_comment_update(worksheet, &updated, &notes, sheet)
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        let command = Command::Sheet(SheetCommand::RemoveThreadedComment {
            sheet: worksheet,
            expected: thread.clone(),
            placeholder: placeholder.cloned(),
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += 1;
        Ok(Value::Empty)
    }

    fn thread_author_member(
        &mut self,
        key: PostKey,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let thread = self.find_thread(&key.thread)?;
        let post = thread.posts.get(key.index).ok_or_else(missing_thread)?;
        match (name, args) {
            ("name", []) => Ok(Some(Value::Text(post.author.clone()))),
            ("parent", []) => self.register_thread_post(key).map(Some),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
            ("name" | "parent" | "application" | "creator", _) => {
                Err(HostError::new(450, "Wrong number of Author arguments"))
            }
            _ => Ok(None),
        }
    }

    fn register_thread_post(&mut self, key: PostKey) -> Result<Value, HostError> {
        if key.index >= self.find_thread(&key.thread)?.posts.len() {
            return Err(missing_thread());
        }
        self.ranges.threads.register(ThreadObject::Post(key))
    }

    fn find_thread(&self, key: &ThreadKey) -> Result<&ThreadedComment, HostError> {
        let mut matches = self
            .sheet(key.worksheet)?
            .threads
            .iter()
            .filter(|thread| thread.id == key.id);
        let thread = matches.next().ok_or_else(missing_thread)?;
        if matches.next().is_some() {
            return Err(HostError::new(
                1004,
                "Threaded comment has a duplicate identity",
            ));
        }
        Ok(thread)
    }
}

fn top_post(worksheet: SlideId, thread: &ThreadedComment) -> Result<PostKey, HostError> {
    if thread.id.is_empty() || thread.posts.is_empty() {
        return Err(missing_thread());
    }
    Ok(PostKey {
        thread: ThreadKey {
            worksheet,
            id: thread.id.clone(),
        },
        index: 0,
    })
}

fn missing_thread() -> HostError {
    HostError::new(1004, "Threaded comment is unavailable")
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use crate::vba_host::run_workbook_macro;
    use ibis_doc_model::{
        Command, Document, SheetCommand, SheetComment, ThreadPost, ThreadedComment,
    };
    use ibis_formats::{Kind, blank_file, open};

    #[test]
    fn vba_reads_actual_threaded_comments_including_authors_and_timestamp_ordered_replies() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let post = |author: &str, date: &str, text: &str| ThreadPost {
            author: author.into(),
            date: date.into(),
            text: text.into(),
        };
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet,
                    row: 1,
                    column: 1,
                    thread: Some(ThreadedComment {
                        id: "{11111111-1111-1111-1111-111111111111}".into(),
                        posts: vec![
                            post("Alice", "2026-11-01T00:00:00Z", "Audit"),
                            post("Bob", "2026-11-03T12:00:00Z", "Later"),
                            post("Chloe", "2026-11-02T12:00:00Z", "Earlier"),
                        ],
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet,
                    row: 2,
                    column: 2,
                    thread: Some(ThreadedComment {
                        id: "{22222222-2222-2222-2222-222222222222}".into(),
                        posts: vec![post("Dylan", "2026-11-02T00:00:00Z", "Complete")],
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet,
                    row: 0,
                    column: 0,
                    comment: Some(SheetComment {
                        author: "Auditor".into(),
                        text: "Local note".into(),
                        ..Default::default()
                    }),
                }),
            ])
            .unwrap();
        let saved = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let imported = open(saved).unwrap();
        let mut document = Document::new(imported.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Verify()
    Dim top As Excel.CommentThreaded, reply As Excel.CommentThreaded, writer As Excel.Author
    Dim allThreads As Excel.CommentsThreaded, replies As Excel.CommentsThreaded
    Set allThreads = ActiveSheet.CommentsThreaded
    Set top = Range("B2:C3").CommentThreaded
    Set writer = top.Author
    Set replies = top.Replies
    Debug.Print TypeOf top Is Excel.CommentThreaded, TypeName(replies), TypeName(writer), writer.Name
    Debug.Print allThreads.Count, allThreads.Parent.Name, allThreads(Index:=1) Is top, ActiveSheet.CommentsThreaded(Index:=1) Is top, top.Parent.Address
    Debug.Print top.Text, replies.Count, replies.Parent Is top, writer.Parent Is top
    For Each reply In replies
        Debug.Print reply.Text, reply.Author.Name, reply.Parent Is top, reply.Replies.Count
    Next
    Set reply = top.Replies(Index:=1)
    Debug.Print reply Is replies.Item(1), reply.Author Is replies(1).Author
    For Each top In allThreads
        Debug.Print top.Text
    Next
    Debug.Print Range("A1").CommentThreaded Is Nothing, Range("B2").Comment Is Nothing, Range("A1").Comment.Text
    On Error Resume Next
    Set reply = replies.Item(3)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tCommentsThreaded\tAuthor\tAlice",
                "2\tSheet1\tTrue\tTrue\t$B$2",
                "Audit\t2\tTrue\tTrue",
                "Earlier\tChloe\tTrue\t0",
                "Later\tBob\tTrue\t0",
                "True\tTrue",
                "Audit",
                "Complete",
                "True\tTrue\tLocal note",
                "1004",
            ]
        );
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn vba_edit_and_delete_threaded_comments_preserve_other_package_data() {
        use crate::vba_host::WorkbookMacro;

        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let first = "{11111111-1111-1111-1111-111111111111}";
        let second = "{22222222-2222-2222-2222-222222222222}";
        let native_reply = "{33333333-3333-3333-3333-333333333333}";
        let post = |author: &str, text: &str| ThreadPost {
            author: author.into(),
            date: "2026-11-03T12:00:00Z".into(),
            text: text.into(),
        };
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetComment {
                    sheet,
                    row: 0,
                    column: 0,
                    comment: Some(SheetComment {
                        author: "Independent".into(),
                        text: "Keep the regular note".into(),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet,
                    row: 2,
                    column: 2,
                    comment: Some(SheetComment {
                        author: format!("tc={second}"),
                        text: "Compatibility placeholder".into(),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet,
                    row: 1,
                    column: 1,
                    thread: Some(ThreadedComment {
                        id: first.into(),
                        posts: vec![post("Alice", "Audit"), post("Bob", "Reply")],
                        done: true,
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet,
                    row: 2,
                    column: 2,
                    thread: Some(ThreadedComment {
                        id: second.into(),
                        posts: vec![
                            post("Chloe", "Mentioned person"),
                            post("Dina", "Remove this reply"),
                        ],
                        ..Default::default()
                    }),
                }),
            ])
            .unwrap();
        let bytes = opened
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut native = ibis_ooxml::Package::open(bytes).unwrap();
        let part = native
            .names()
            .find(|name| name.starts_with("xl/threadedComments/"))
            .unwrap()
            .to_owned();
        let people = native
            .names()
            .find(|name| name.starts_with("xl/persons/"))
            .unwrap()
            .to_owned();
        let original_people = native.read(&people).unwrap();
        let notes_part = native
            .names()
            .find(|name| name.starts_with("xl/comments"))
            .unwrap()
            .to_owned();
        let vml_part = native
            .names()
            .find(|name| name.ends_with(".vml"))
            .unwrap()
            .to_owned();
        let notes_xml = native.xml_mut(&notes_part).unwrap();
        let notes_root = notes_xml.root_element().unwrap();
        let list = notes_xml.child(notes_root, "commentList").unwrap();
        let notes = notes_xml
            .children_named(list, "comment")
            .collect::<Vec<_>>();
        assert_eq!(notes.len(), 2);
        assert_eq!(notes_xml.attr(notes[0], "ref"), Some("A1"));
        assert_eq!(notes_xml.attr(notes[1], "ref"), Some("C3"));
        notes_xml.set_attr(notes[0], "guid", first);
        notes_xml.set_attr(notes[1], "guid", second);
        notes_xml.set_attr(
            notes_root,
            "xmlns:xr",
            "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
        );
        notes_xml.set_attr(notes[1], "xr:uid", second);
        let vml_xml = native.xml_mut(&vml_part).unwrap();
        let vml_root = vml_xml.root_element().unwrap();
        let shapes = vml_xml
            .children_named(vml_root, "shape")
            .collect::<Vec<_>>();
        assert_eq!(shapes.len(), 2);
        vml_xml.set_attr(shapes[0], "title", "Keep this VML data");
        let xml = native.xml_mut(&part).unwrap();
        let root = xml.root_element().unwrap();
        let nodes = xml
            .children_named(root, "threadedComment")
            .collect::<Vec<_>>();
        assert_eq!(nodes.len(), 4);
        let reply = nodes[1];
        let native_person = xml.attr(reply, "personId").unwrap().to_owned();
        xml.set_attr(reply, "id", native_reply);
        let extensions = xml.append_element(reply, "extLst");
        let extension = xml.append_element(extensions, "x:ext");
        xml.set_attr(extension, "uri", "urn:example:unrecognized-data");
        let data = xml.append_element(extension, "retained");
        xml.set_text(data, "Preserve this exactly");
        let mentions = xml.append_element(nodes[2], "mentions");
        let marker = xml.append_element(mentions, "mention");
        xml.set_attr(marker, "startIndex", "0");
        xml.set_attr(marker, "length", "9");
        let mut mismatched = native.clone();
        mismatched
            .xml_mut(&notes_part)
            .unwrap()
            .set_attr(notes[1], "xr:uid", first);
        let invalid = open(mismatched.save(Default::default()).unwrap()).unwrap();
        let workbook = open(native.save(Default::default()).unwrap()).unwrap();
        let source = Arc::new(workbook.source);
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Option Explicit
Sub Read()
    Debug.Print Range("B2").CommentThreaded.Text, Range("B2").CommentThreaded.Replies(1).Text, Range("C3").CommentThreaded.Text
End Sub
Sub Edit()
    Dim comment As CommentThreaded, reply As CommentThreaded
    Set comment = Range("B2").CommentThreaded
    Set reply = comment.Replies(1)
    comment.Text Text:=" ready", Start:=6, Overwrite:=False
    reply.Text Text:="Updated & <verified>"
    Debug.Print comment.Text, reply.Text, reply.Author.Name
    On Error Resume Next
    Range("C3").CommentThreaded.Text "Blocked"
    Debug.Print Err.Number, Range("C3").CommentThreaded.Text
End Sub
Sub DeleteThread()
    Dim doomed As CommentThreaded
    Set doomed = Range("C3").CommentThreaded
    On Error Resume Next
    Range("B2").CommentThreaded.Replies(1).Delete
    Debug.Print Err.Number, Range("B2").CommentThreaded.Replies.Count
    On Error GoTo 0
    doomed.Delete
    Debug.Print Range("C3").CommentThreaded Is Nothing, ActiveSheet.CommentsThreaded.Count
    Debug.Print Range("C3").Comment Is Nothing, Range("A1").Comment.Text
    On Error Resume Next
    Debug.Print doomed.Text
    Debug.Print Err.Number
End Sub
Sub DeleteLastThread()
    Range("B2").CommentThreaded.Delete
End Sub
Sub Abort()
    Range("B2").CommentThreaded.Text "This must roll back"
    Range("C3").CommentThreaded.Delete
    Err.Raise 5
End Sub
"#;
        let cut_code = r#"
Sub AbortCut()
    Range("C3").Cut Destination:=Range("E5")
    Err.Raise 5
End Sub
Sub CutThreads()
    Range("C3").Cut Destination:=Range("E5")
    Range("B2").Cut Destination:=Range("C3")
End Sub
Sub CutIntoExistingThread()
    Range("B2").Cut Destination:=Range("C3")
End Sub
Sub ReadMoved()
    Debug.Print Range("B2").CommentThreaded Is Nothing
    Debug.Print Range("C3").CommentThreaded.Text, Range("C3").CommentThreaded.Replies(1).Text
    Debug.Print Range("E5").CommentThreaded.Text, Range("A1").Comment.Text
End Sub
"#;
        let mut cut_project = WorkbookMacro::load(cut_code).unwrap();
        cut_project.set_workbook_source(Some(source.clone()));
        let mut moved = Document::new(document.presentation().clone());
        assert!(
            cut_project
                .invoke(&mut moved, sheet, "AbortCut", &[])
                .is_err()
        );
        assert_eq!(moved.undo_len(), 0);
        assert_eq!(
            moved.presentation().workbook,
            document.presentation().workbook
        );
        cut_project
            .invoke(&mut moved, sheet, "CutThreads", &[])
            .unwrap();
        let cut_saved = source
            .save(moved.presentation(), Default::default())
            .unwrap();
        let cut_package = ibis_ooxml::Package::open(cut_saved.clone()).unwrap();
        assert_eq!(cut_package.read(&people).unwrap(), original_people);
        let posts = cut_package.xml(&part).unwrap();
        let root = posts.root_element().unwrap();
        let cut_nodes = posts
            .children_named(root, "threadedComment")
            .collect::<Vec<_>>();
        assert_eq!(cut_nodes.len(), 4);
        assert_eq!(posts.attr(cut_nodes[0], "ref"), Some("C3"));
        assert_eq!(posts.attr(cut_nodes[1], "ref"), Some("C3"));
        assert_eq!(posts.attr(cut_nodes[1], "id"), Some(native_reply));
        assert!(
            posts
                .path(cut_nodes[1], &["extLst", "ext", "retained"])
                .is_some()
        );
        assert_eq!(posts.attr(cut_nodes[2], "ref"), Some("E5"));
        assert_eq!(posts.attr(cut_nodes[3], "ref"), Some("E5"));
        assert!(posts.path(cut_nodes[2], &["mentions", "mention"]).is_some());
        let cut_notes = cut_package.xml(&notes_part).unwrap();
        let list = cut_notes
            .child(cut_notes.root_element().unwrap(), "commentList")
            .unwrap();
        let cut_notes_items = cut_notes
            .children_named(list, "comment")
            .collect::<Vec<_>>();
        assert_eq!(cut_notes.attr(cut_notes_items[0], "ref"), Some("A1"));
        assert_eq!(cut_notes.attr(cut_notes_items[1], "ref"), Some("E5"));
        assert_eq!(cut_notes.attr(cut_notes_items[1], "guid"), Some(second));
        assert_eq!(
            cut_notes.attr_local(cut_notes_items[1], "uid"),
            Some(second)
        );
        let cut_vml = cut_package.xml(&vml_part).unwrap();
        let root = cut_vml.root_element().unwrap();
        let cut_shapes = cut_vml.children_named(root, "shape").collect::<Vec<_>>();
        assert_eq!(
            cut_vml.attr(cut_shapes[0], "title"),
            Some("Keep this VML data")
        );
        for coordinate in ["Row", "Column"] {
            assert_eq!(
                cut_vml.text(
                    cut_vml
                        .path(cut_shapes[1], &["ClientData", coordinate])
                        .unwrap()
                ),
                "4"
            );
        }
        let mut reopened_cut = Document::new(open(cut_saved).unwrap().presentation);
        let reopened_cut_sheet = reopened_cut.presentation().slides[0].id;
        assert_eq!(
            cut_project
                .invoke(&mut reopened_cut, reopened_cut_sheet, "ReadMoved", &[])
                .unwrap()
                .immediate_output,
            [
                "True",
                "Audit\tReply",
                "Mentioned person\tKeep the regular note"
            ]
        );
        assert!(moved.undo());
        let mut overwritten = Document::new(document.presentation().clone());
        cut_project
            .invoke(&mut overwritten, sheet, "CutIntoExistingThread", &[])
            .unwrap();
        let replaced = open(
            source
                .save(overwritten.presentation(), Default::default())
                .unwrap(),
        )
        .unwrap();
        let replaced_sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(&replaced.presentation.slides[0]).unwrap();
        assert_eq!(replaced_sheet.threads.len(), 1);
        assert_eq!(replaced_sheet.thread_at(2, 2).unwrap().id, first);
        assert!(replaced_sheet.comment_at(2, 2).is_none());
        let mut project = WorkbookMacro::load(code).unwrap();
        let mut rejected = Document::new(invalid.presentation);
        let rejected_sheet = rejected.presentation().slides[0].id;
        project.set_workbook_source(Some(Arc::new(invalid.source)));
        assert!(
            project
                .invoke(&mut rejected, rejected_sheet, "DeleteThread", &[])
                .is_err()
        );
        assert_eq!(rejected.undo_len(), 0);
        assert_eq!(
            project
                .invoke(&mut rejected, rejected_sheet, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Audit\tReply\tMentioned person"]
        );
        project.set_workbook_source(Some(source.clone()));
        assert!(project.invoke(&mut document, sheet, "Abort", &[]).is_err());
        assert_eq!(document.undo_len(), 0);
        assert_eq!(
            project
                .invoke(&mut document, sheet, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Audit\tReply\tMentioned person"]
        );
        assert_eq!(
            project
                .invoke(&mut document, sheet, "Edit", &[])
                .unwrap()
                .immediate_output,
            [
                "Audit ready\tUpdated & <verified>\tBob",
                "1004\tMentioned person"
            ]
        );
        let saved = source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        assert_eq!(package.read(&people).unwrap(), original_people);
        let xml = package.xml(&part).unwrap();
        let root = xml.root_element().unwrap();
        let nodes = xml
            .children_named(root, "threadedComment")
            .collect::<Vec<_>>();
        assert_eq!(nodes.len(), 4);
        assert_eq!(xml.attr(nodes[0], "id"), Some(first));
        assert_eq!(xml.attr(nodes[0], "done"), Some("1"));
        assert_eq!(xml.attr(nodes[1], "id"), Some(native_reply));
        assert_eq!(xml.attr(nodes[1], "parentId"), Some(first));
        assert_eq!(xml.attr(nodes[1], "personId"), Some(native_person.as_str()));
        assert_eq!(xml.attr(nodes[1], "dT"), Some("2026-11-03T12:00:00Z"));
        assert_eq!(
            xml.text(xml.path(nodes[1], &["extLst", "ext", "retained"]).unwrap()),
            "Preserve this exactly"
        );
        assert!(xml.path(nodes[2], &["mentions", "mention"]).is_some());
        let mut reopened = Document::new(open(saved).unwrap().presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut reopened, reopened_sheet, code, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Audit ready\tUpdated & <verified>\tMentioned person"]
        );
        assert_eq!(
            project
                .invoke(&mut document, sheet, "DeleteThread", &[])
                .unwrap()
                .immediate_output,
            ["1004\t1", "True\t1", "True\tKeep the regular note", "1004"]
        );
        assert_eq!(document.undo_len(), 2);
        let mut ui_document = Document::new(reopened.presentation().clone());
        ui_document
            .execute(vec![Command::Sheet(SheetCommand::SetThreadedComment {
                sheet: reopened_sheet,
                row: 2,
                column: 2,
                thread: None,
            })])
            .unwrap();
        let ui_read = "Sub Check\nDebug.Print Range(\"C3\").CommentThreaded Is Nothing, Range(\"C3\").Comment Is Nothing, Range(\"A1\").Comment.Text\nEnd Sub";
        let ui_saved = open(
            source
                .save(ui_document.presentation(), Default::default())
                .unwrap(),
        )
        .unwrap();
        let mut ui_reopened = Document::new(ui_saved.presentation);
        let ui_sheet = ui_reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(&mut ui_reopened, ui_sheet, ui_read, "Check", &[])
                .unwrap()
                .immediate_output,
            ["True\tTrue\tKeep the regular note"]
        );
        assert!(ui_document.undo());
        let saved = source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        assert_eq!(package.read(&people).unwrap(), original_people);
        let xml = package.xml(&part).unwrap();
        let root = xml.root_element().unwrap();
        let nodes = xml
            .children_named(root, "threadedComment")
            .collect::<Vec<_>>();
        assert_eq!(nodes.len(), 2);
        assert_eq!(xml.attr(nodes[0], "id"), Some(first));
        assert_eq!(xml.attr(nodes[1], "id"), Some(native_reply));
        let notes = package.xml(&notes_part).unwrap();
        let list = notes
            .child(notes.root_element().unwrap(), "commentList")
            .unwrap();
        let notes_nodes = notes.children_named(list, "comment").collect::<Vec<_>>();
        assert_eq!(notes_nodes.len(), 1);
        assert_eq!(notes.attr(notes_nodes[0], "ref"), Some("A1"));
        assert_eq!(notes.attr(notes_nodes[0], "guid"), Some(first));
        let vml = package.xml(&vml_part).unwrap();
        let shapes = vml
            .children_named(vml.root_element().unwrap(), "shape")
            .collect::<Vec<_>>();
        assert_eq!(shapes.len(), 1);
        assert_eq!(vml.attr(shapes[0], "title"), Some("Keep this VML data"));

        assert_eq!(xml.attr(nodes[1], "parentId"), Some(first));
        assert_eq!(xml.attr(nodes[1], "personId"), Some(native_person.as_str()));
        assert_eq!(xml.attr(nodes[1], "dT"), Some("2026-11-03T12:00:00Z"));
        assert_eq!(
            xml.text(xml.path(nodes[1], &["extLst", "ext", "retained"]).unwrap()),
            "Preserve this exactly"
        );
        let reopened = open(saved).unwrap();
        let mut reopened = Document::new(reopened.presentation);
        let reopened_sheet = reopened.presentation().slides[0].id;
        assert_eq!(
            run_workbook_macro(
                &mut reopened,
                reopened_sheet,
                "Sub Check\nDebug.Print ActiveSheet.CommentsThreaded.Count\nEnd Sub",
                "Check",
                &[]
            )
            .unwrap()
            .immediate_output,
            ["1"]
        );
        let reopened = open(package.save(Default::default()).unwrap()).unwrap();
        let reopened_source = Arc::new(reopened.source);
        let mut reopened_document = Document::new(reopened.presentation);
        let reopened_sheet = reopened_document.presentation().slides[0].id;
        project.set_workbook_source(Some(reopened_source.clone()));
        project
            .invoke(
                &mut reopened_document,
                reopened_sheet,
                "DeleteLastThread",
                &[],
            )
            .unwrap();
        let saved = reopened_source
            .save(reopened_document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved).unwrap();
        assert!(!package.contains(&part));
        assert_eq!(package.read(&people).unwrap(), original_people);
        assert!(
            package
                .names()
                .all(|name| !name.contains("threadedComments"))
        );
        project.set_workbook_source(Some(source));
        assert!(document.undo());
        assert_eq!(
            project
                .invoke(&mut document, sheet, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Audit ready\tUpdated & <verified>\tMentioned person"]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(
            project
                .invoke(&mut document, sheet, "Read", &[])
                .unwrap()
                .immediate_output,
            ["Audit\tReply\tMentioned person"]
        );
    }
}
