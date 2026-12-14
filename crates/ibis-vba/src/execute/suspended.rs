// SPDX-License-Identifier: AGPL-3.0-only

//! Transfer dormant module variables without moving live Rc handles between threads.

use super::{Binding, Session, Slots, Type, Value, new_slot};
use crate::VbaArray;
use std::collections::BTreeMap;

type RestoreValue = Box<dyn FnOnce() -> Value + Send>;
enum SavedValue {
    Plain(RestoreValue),
    Form(usize),
}
type Variables = BTreeMap<String, (Type, bool, bool, SavedValue)>;

fn capture(value: &Value, depth: usize, budget: &mut usize) -> Option<RestoreValue> {
    if depth > 32 {
        return None;
    }
    // Shared VBA arrays may contain the same large text buffer many
    // times. Charge for the materialized copy, including nested elements.
    let extra = match value {
        Value::Text(s) => s.len(),
        Value::Utf16(s) => s.len().checked_mul(2)?,
        Value::ByteString(s) => s.len(),
        _ => 0,
    };
    *budget = budget.checked_sub(1 + extra.div_ceil(128))?;
    macro_rules! scalar {
        ($kind:ident, $v:expr) => {{
            let v = $v.clone();
            Box::new(move || Value::$kind(v))
        }};
    }
    Some(match value {
        Value::Empty => Box::new(|| Value::Empty),
        Value::Null => Box::new(|| Value::Null),
        Value::Missing => Box::new(|| Value::Missing),
        Value::Nothing => Box::new(|| Value::Nothing),
        Value::Error(n) => scalar!(Error, n),
        Value::Byte(n) => scalar!(Byte, n),
        Value::Integer(n) => scalar!(Integer, n),
        Value::Long(n) => scalar!(Long, n),
        Value::LongLong(n) => scalar!(LongLong, n),
        Value::Single(n) => scalar!(Single, n),
        Value::Double(n) => scalar!(Double, n),
        Value::Boolean(n) => scalar!(Boolean, n),
        Value::Date(n) => scalar!(Date, n),
        Value::Currency(n) => scalar!(Currency, n),
        Value::Decimal(n) => scalar!(Decimal, n),
        Value::Text(n) => scalar!(Text, n),
        Value::Utf16(n) => scalar!(Utf16, n),
        Value::ByteString(n) => scalar!(ByteString, n),
        Value::Record(record) => {
            let ty = Type::Record(record.layout.clone());
            let fields = record
                .stored_fields()
                .map(|(index, value)| Some((index, capture(value, depth + 1, budget)?)))
                .collect::<Option<Vec<_>>>()?;
            Box::new(move || {
                let Value::Record(mut result) = Value::default_for(&ty) else {
                    unreachable!("record default")
                };
                for (index, read) in fields {
                    result.write(index, read());
                }
                Value::Record(result)
            })
        }
        Value::Array(array) => {
            let element = array.element.clone();
            let bounds = array.bounds.clone();
            let entries = array
                .stored_entries()
                .map(|(indices, value)| Some((indices.clone(), capture(value, depth + 1, budget)?)))
                .collect::<Option<Vec<_>>>()?;
            Box::new(move || {
                let mut array = VbaArray::new(element, bounds);
                for (indices, read) in entries {
                    array
                        .insert(indices, read())
                        .expect("stored array index within original bounds");
                }
                Value::Array(Box::new(array))
            })
        }
        Value::Object(_) | Value::Instance(_) => return None,
    })
}

fn save(slots: &Slots, budget: &mut usize, forms: &[super::ClassObject]) -> Option<Variables> {
    slots
        .iter()
        .map(|(name, binding)| {
            let slot = binding.slot.try_borrow().ok()?;
            if binding.variant_reference
                || slot.event_connection.is_some()
                || slot.param_entries.is_some()
                || slot.element.is_some()
                || slot.record_field.is_some()
                || slot.array_locks != 0
                || slot.array_iterations != 0
            {
                return None;
            }
            Some((
                name.clone(),
                (
                    slot.kind.clone(),
                    slot.read_only,
                    slot.auto_new,
                    match &slot.value {
                        Value::Instance(form) if form.1.is_none() => {
                            let index = forms.iter().position(|candidate| form == candidate)?;
                            SavedValue::Form(index)
                        }
                        value => SavedValue::Plain(capture(value, 0, budget)?),
                    },
                ),
            ))
        })
        .collect()
}

fn restore(saved: Variables, forms: &[super::ClassObject]) -> Slots {
    saved
        .into_iter()
        .map(|(name, (kind, read_only, auto_new, read))| {
            let value = match read {
                SavedValue::Plain(read) => read(),
                SavedValue::Form(index) => Value::Instance(forms[index].clone()),
            };
            let slot = new_slot(kind, value);
            slot.borrow_mut().read_only = read_only;
            slot.borrow_mut().auto_new = auto_new;
            (name, Binding::from(slot))
        })
        .collect()
}

impl Session {
    /// Copy dormant state into an independently compiled instance of the same
    /// source. Callers must compare source revisions before applying the copy.
    /// Open resources and object graphs remain bound to their owning thread.
    pub fn suspended_variables(&self) -> Option<impl FnOnce(&mut Self) + Send + use<>> {
        if !self.open_forms.is_empty() {
            return None;
        }
        self.suspended_dialog_variables()
    }

    /// Transfer a dormant project along with its loaded UserForm instances.
    /// The host must separately retain the matching designer state and verify
    /// the project sources before restoring the instance fields.
    pub fn suspended_dialog_variables(&self) -> Option<impl FnOnce(&mut Self) + Send + use<>> {
        use super::{ClassInstance, ClassObject, user_forms::State};
        use std::{cell::RefCell, rc::Rc};
        if !self.input_files.is_empty()
            || !self.output_files.is_empty()
            || self.directory_search.is_some()
            || !self.finalizers.is_empty()
            || self.default_instances.values().any(|binding| {
                binding
                    .slot
                    .try_borrow()
                    .map_or(true, |slot| match &slot.value {
                        Value::Nothing | Value::Empty => false,
                        Value::Instance(object) => !self.open_forms.contains(object),
                        _ => true,
                    })
            })
        {
            return None;
        }
        let mut budget = 65_536;
        let mut forms = Vec::new();
        for form in &self.open_forms {
            let instance = &form.0;
            let name = instance.class_name.clone();
            let default = self.default_instances.get(&name)?.slot.try_borrow().ok()?;
            let is_default = matches!(&default.value, Value::Instance(current) if current == form);
            if instance.form_state.as_ref()?.get() != State::Loaded {
                return None;
            }
            let lifetime = instance.form_host_lifetime.try_borrow().ok()?.clone()?;
            let fields = save(&*instance.fields.try_borrow().ok()?, &mut budget, &self.open_forms)?;
            let statics = instance
                .statics
                .try_borrow()
                .ok()?
                .iter()
                .map(|(key, slots)| Some((key.clone(), save(slots, &mut budget, &self.open_forms)?)))
                .collect::<Option<Vec<_>>>()?;
            forms.push((
                name,
                is_default,
                instance.form_load_order.get(),
                lifetime,
                fields,
                statics,
            ));
        }
        let globals = save(&self.globals, &mut budget, &self.open_forms)?;
        let statics = self
            .statics
            .iter()
            .map(|(key, slots)| Some((key.clone(), save(slots, &mut budget, &self.open_forms)?)))
            .collect::<Option<Vec<_>>>()?;
        let seed = self.random_seed;
        let calendar = self.hijri_calendar;
        Some(move |session: &mut Self| {
            session.open_forms.clear();
            session.default_instances.values().for_each(|binding| {
                binding.slot.borrow_mut().value = Value::Nothing;
            });
            session.objects.retain(|object| object.strong_count() != 0);
            // Fields and Static locals can point to Me or a later instance.
            // Allocate all identities on this thread before binding any edges.
            let mut contents = Vec::with_capacity(forms.len());
            for (name, is_default, order, lifetime, fields, properties) in forms {
                let class = &session.classes[&name];
                let object = ClassObject(
                    Rc::new(ClassInstance {
                        class_name: name.clone(),
                        type_name: class.name.clone(),
                        module: class.module.clone(),
                        fields: RefCell::new(Slots::default()),
                        collection: None,
                        dictionary: None,
                        regexp: None,
                        user_forms_collection: false,
                        err_object: false,
                        form_state: Some(State::Loaded.into()),
                        form_load_order: order.into(),
                        form_host_lifetime: RefCell::new(Some(lifetime)),
                        statics: RefCell::default(),
                        owner: session.identity.clone(),
                    }),
                    None,
                );
                session.objects.push(Rc::downgrade(&object.0));
                if is_default {
                    session.default_instances[&name].slot.borrow_mut().value =
                        Value::Instance(object.clone());
                }
                session.open_forms.push(object);
                contents.push((fields, properties));
            }
            for (form, (fields, properties)) in session.open_forms.iter().zip(contents) {
                *form.0.fields.borrow_mut() = restore(fields, &session.open_forms);
                *form.0.statics.borrow_mut() = properties
                    .into_iter()
                    .map(|(key, state)| (key, restore(state, &session.open_forms)))
                    .collect();
            }
            session.globals = restore(globals, &session.open_forms);
            session.statics = statics
                .into_iter()
                .map(|(k, vars)| (k, restore(vars, &session.open_forms)))
                .collect();
            session.random_seed = seed;
            session.hijri_calendar = calendar;
        })
    }
}

#[cfg(test)]
mod tests {
    use crate::parse_module;

    #[test]
    fn suspended_variables_preserve_nested_arrays_and_statics_on_another_thread() {
        let source = r#"
Private items As Variant
Sub First()
    items = Array(Array(5), 9)
    NextValue
End Sub
Sub NextValue()
    Static n As Long
    n = n + 1
    Debug.Print n, items(0)(0), items(1)
End Sub
"#;
        let mut original = parse_module(source).unwrap().load().unwrap();
        original.invoke("First", &[]).unwrap();
        let saved = original.suspended_variables().unwrap();
        let returned = std::thread::spawn(move || {
            let mut worker = parse_module(source).unwrap().load().unwrap();
            saved(&mut worker);
            assert_eq!(
                worker.invoke("NextValue", &[]).unwrap().immediate_output,
                ["2\t5\t9"]
            );
            worker.suspended_variables().unwrap()
        })
        .join()
        .unwrap();
        returned(&mut original);
        assert_eq!(
            original.invoke("NextValue", &[]).unwrap().immediate_output,
            ["3\t5\t9"]
        );
    }

    #[test]
    fn transfer_keeps_sparse_udt_arrays_and_nested_fixed_strings() {
        let source = r#"
Private Type Address
    postal As String * 4
End Type
Private Type Customer
    place As Address
    visits As Long
End Type
Private clients(1 To 20) As Customer
Sub Initialize()
    clients(7).place.postal = "JP"
    clients(7).visits = 4
End Sub
Sub Visit()
    clients(7).visits = clients(7).visits + 1
    Debug.Print clients(7).place.postal, clients(7).visits, clients(8).visits
End Sub
"#;
        let mut original = parse_module(source).unwrap().load().unwrap();
        original.invoke("Initialize", &[]).unwrap();
        let saved = original.suspended_variables().unwrap();
        std::thread::spawn(move || {
            let mut worker = parse_module(source).unwrap().load().unwrap();
            saved(&mut worker);
            worker.invoke("Visit", &[]).unwrap();
            assert_eq!(
                worker.invoke("Visit", &[]).unwrap().immediate_output,
                ["JP  \t6\t0"]
            );
        })
        .join()
        .unwrap();
        assert_eq!(
            original.invoke("Visit", &[]).unwrap().immediate_output,
            ["JP  \t5\t0"]
        );
    }

    #[test]
    fn transfer_charges_nested_text_before_cloning_it() {
        let text = crate::Value::Text("x".repeat(256));
        assert!(super::capture(&text, 0, &mut 2).is_none());
        assert!(super::capture(&text, 0, &mut 3).is_some());
    }

    #[test]
    fn never_transfers_live_object_references() {
        let mut session =
            parse_module("Private x As Object\nSub Main()\nSet x = New Collection\nEnd Sub")
                .unwrap()
                .load()
                .unwrap();
        session.invoke("Main", &[]).unwrap();
        assert!(session.suspended_variables().is_none());
    }
}
