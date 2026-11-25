// SPDX-License-Identifier: AGPL-3.0-only

use std::{collections::BTreeMap, sync::Arc};

use ibis_doc_model::{CellRange, SlideId, ThreadedComment};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_OBJECTS, RangeView, WorksheetHost, XL_CREATOR_CODE, corners,
    excel_index,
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
        let post = thread.posts.get(key.index).ok_or_else(missing_thread)?;
        match (name, args) {
            ("text", []) => Ok(Some(Value::Text(post.text.clone()))),
            ("replies", args) => self.thread_collection(Collection::Replies(key), args),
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
            ("text" | "author" | "parent" | "application" | "creator", _) => Err(HostError::new(
                450,
                "Wrong number of CommentThreaded arguments",
            )),
            _ => Ok(None),
        }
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
}
