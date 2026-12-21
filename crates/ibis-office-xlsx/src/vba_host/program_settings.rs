// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;
use std::fs::{self, File, OpenOptions};
use std::io::{ErrorKind, Read, Write};
use std::path::{Path, PathBuf};

use ibis_vba::HostError;

const MAX_STORE_SIZE: usize = 1024 * 1024;
type KeyValues = Vec<(String, String)>;
type Programs = BTreeMap<String, BTreeMap<String, KeyValues>>;

pub(super) struct Store {
    folder: PathBuf,
}

impl Store {
    pub(super) fn user() -> Result<Self, HostError> {
        let folder = ibis_office_base::app_data::base()
            .ok_or_else(|| HostError::new(70, "The user's VBA settings directory is unavailable"))?
            .join("ibisOffice")
            .join("vba-settings");
        Ok(Self { folder })
    }

    pub(super) fn read(&self, app: &str, section: &str) -> Result<KeyValues, HostError> {
        let mut programs = self.load()?;
        Ok(programs
            .get_mut(&app.to_lowercase())
            .and_then(|sections| sections.remove(&section.to_lowercase()))
            .unwrap_or_default())
    }

    pub(super) fn save(
        &self,
        app: &str,
        section: &str,
        key: &str,
        value: &str,
    ) -> Result<(), HostError> {
        self.update(|programs| {
            let section = programs
                .entry(app.to_lowercase())
                .or_default()
                .entry(section.to_lowercase())
                .or_default();
            let key_lower = key.to_lowercase();
            if let Some((_, existing)) = section
                .iter_mut()
                .find(|(name, _)| name.to_lowercase() == key_lower)
            {
                *existing = value.to_owned();
            } else {
                section.push((key.into(), value.into()));
            }
            Ok(())
        })
    }

    pub(super) fn delete(
        &self,
        app: &str,
        section: &str,
        key: Option<&str>,
    ) -> Result<(), HostError> {
        self.update(|programs| {
            let app = app.to_lowercase();
            let section = section.to_lowercase();
            let missing = || HostError::new(5, "The requested program setting does not exist");
            let sections = programs.get_mut(&app).ok_or_else(missing)?;
            if let Some(key) = key {
                let key = key.to_lowercase();
                let entries = sections.get_mut(&section).ok_or_else(missing)?;
                let index = entries
                    .iter()
                    .position(|(name, _)| name.to_lowercase() == key)
                    .ok_or_else(missing)?;
                entries.remove(index);
            } else {
                sections.remove(&section).ok_or_else(missing)?;
                if sections.is_empty() {
                    programs.remove(&app);
                }
            }
            Ok(())
        })
    }

    fn load(&self) -> Result<Programs, HostError> {
        let file = match File::open(self.path()) {
            Ok(file) => file,
            Err(error) if error.kind() == ErrorKind::NotFound => return Ok(Programs::new()),
            Err(error) => return Err(io_error(error)),
        };
        let mut data = Vec::new();
        file.take(MAX_STORE_SIZE as u64 + 1)
            .read_to_end(&mut data)
            .map_err(io_error)?;
        if data.len() > MAX_STORE_SIZE {
            return Err(store_limit());
        }
        serde_json::from_slice(&data)
            .map_err(|_| HostError::new(57, "The VBA settings file is invalid"))
    }

    fn update(
        &self,
        change: impl FnOnce(&mut Programs) -> Result<(), HostError>,
    ) -> Result<(), HostError> {
        fs::create_dir_all(&self.folder).map_err(io_error)?;
        let lock = OpenOptions::new()
            .create(true)
            .write(true)
            .truncate(false)
            .open(self.folder.join("settings.lock"))
            .map_err(io_error)?;
        lock.lock().map_err(io_error)?;
        let mut programs = self.load()?;
        change(&mut programs)?;
        let data = serde_json::to_vec(&programs)
            .map_err(|_| HostError::new(57, "Cannot serialize VBA settings"))?;
        if data.len() > MAX_STORE_SIZE {
            return Err(store_limit());
        }
        let mut file = tempfile::NamedTempFile::new_in(&self.folder).map_err(io_error)?;
        file.write_all(&data).map_err(io_error)?;
        file.as_file().sync_all().map_err(io_error)?;
        file.persist(self.path())
            .map_err(|error| io_error(error.error))?;
        Ok(())
    }

    fn path(&self) -> PathBuf {
        Path::join(&self.folder, "settings.json")
    }
}

fn io_error(error: std::io::Error) -> HostError {
    let number = if error.kind() == ErrorKind::PermissionDenied {
        70
    } else {
        57
    };
    HostError::new(number, format!("VBA program settings: {error}"))
}

fn store_limit() -> HostError {
    HostError::new(7, "The VBA program settings exceed the storage limit")
}

#[cfg(test)]
mod tests {
    use super::*;

    struct IsolatedHost(Store);

    impl ibis_vba::Host for IsolatedHost {
        fn program_settings(&mut self, app: &str, section: &str) -> Result<KeyValues, HostError> {
            self.0.read(app, section)
        }

        fn save_program_setting(
            &mut self,
            app: &str,
            section: &str,
            key: &str,
            value: &str,
        ) -> Result<(), HostError> {
            self.0.save(app, section, key, value)
        }

        fn delete_program_settings(
            &mut self,
            app: &str,
            section: &str,
            key: Option<&str>,
        ) -> Result<(), HostError> {
            self.0.delete(app, section, key)
        }
    }

    #[test]
    fn vba_program_settings_binds_named_arguments_and_returns_zero_based_string_arrays() {
        let directory = tempfile::tempdir().unwrap();
        let mut host = IsolatedHost(Store {
            folder: directory.path().to_owned(),
        });
        let source = r#"
Option Base 1
Sub StoreAndRead()
    VBA.Interaction.SaveSetting Setting:=75, Section:="sizes", AppName:="Probe", Key:="Top"
    SaveSetting "Probe", "sizes", "Left", 50
    Debug.Print GetSetting("probe", "SIZES", "top"), GetSetting(Key:="missing", Section:="sizes", AppName:="Probe", Default:="fallback")
    Dim settings As Variant
    settings = GetAllSettings("Probe", "sizes")
    Debug.Print LBound(settings, 1), UBound(settings, 1), LBound(settings, 2), UBound(settings, 2)
    Debug.Print settings(0, 0), settings(0, 1), settings(1, 0), settings(1, 1)
    DeleteSetting "Probe", "sizes", "left"
    Debug.Print GetSetting("Probe", "sizes", "Left", "gone")
    DeleteSetting "Probe", "sizes"
    Debug.Print IsEmpty(GetAllSettings("probe", "sizes"))
    On Error Resume Next
    DeleteSetting "Probe", "sizes"
    Debug.Print Err.Number
End Sub
"#;
        let output = ibis_vba::parse_module(source)
            .unwrap()
            .load()
            .unwrap()
            .invoke_with_host("StoreAndRead", &[], &mut host)
            .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "75\tfallback",
                "0\t1\t0\t1",
                "Top\t75\tLeft\t50",
                "gone",
                "True",
                "5"
            ]
        );
    }

    #[test]
    fn settings_are_persistent_case_insensitive_and_atomic_on_error() {
        let directory = tempfile::tempdir().unwrap();
        let reopen = || Store {
            folder: directory.path().to_owned(),
        };
        reopen()
            .save("Project", "Defaults", "Key", "日本語")
            .unwrap();
        reopen().save("project", "DEFAULTS", "KEY", "ใหม่").unwrap();
        reopen().save("Project", "Other", "Name", "Keep").unwrap();
        assert_eq!(
            reopen().read("PROJECT", "defaults").unwrap(),
            [("Key".into(), "ใหม่".into())]
        );
        assert_eq!(
            reopen()
                .delete("Project", "Defaults", Some("None"))
                .unwrap_err()
                .number,
            5
        );
        assert!(
            reopen()
                .save("Project", "Defaults", "Key", &"x".repeat(MAX_STORE_SIZE))
                .is_err()
        );
        assert_eq!(reopen().read("Project", "defaults").unwrap()[0].1, "ใหม่");
        reopen().delete("Project", "Defaults", Some("key")).unwrap();
        reopen().delete("Project", "Defaults", None).unwrap();
        assert!(reopen().read("Project", "Defaults").unwrap().is_empty());
        assert_eq!(reopen().read("project", "other").unwrap()[0].1, "Keep");
    }
}
