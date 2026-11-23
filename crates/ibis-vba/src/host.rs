// SPDX-License-Identifier: AGPL-3.0-only

//! The application supplies the objects a VBA module may access.

use crate::Value;

/// An identifier in a single host's object table.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct ObjectHandle(pub u64);

#[derive(Clone, Debug, Eq, PartialEq)]
pub struct HostError {
    pub number: u16,
    pub message: String,
}

impl HostError {
    pub fn new(number: u16, message: impl Into<String>) -> Self {
        Self {
            number,
            message: message.into(),
        }
    }
}

/// Host names are passed in lowercase. A missing root or member returns None.
pub trait Host {
    /// Procedures raised by the most recent host mutation, in dispatch order.
    /// The runtime executes these in the loaded module before advancing the caller.
    fn take_pending_events(&mut self) -> Vec<String> {
        Vec::new()
    }

    fn object_type(&self, _object: ObjectHandle) -> Option<&'static str> {
        None
    }

    fn global(&mut self, _name: &str, _arguments: &[Value]) -> Result<Option<Value>, HostError> {
        Ok(None)
    }

    fn member(
        &mut self,
        _object: ObjectHandle,
        _name: &str,
        _arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        Ok(None)
    }

    fn default_member(
        &mut self,
        _object: ObjectHandle,
        _arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        Ok(None)
    }

    fn set_member(
        &mut self,
        _object: ObjectHandle,
        _name: &str,
        _arguments: &[Value],
        _value: Value,
    ) -> Result<(), HostError> {
        Err(HostError::new(438, "Object does not support this property"))
    }
}

pub(crate) struct NoHost;

impl Host for NoHost {}
