// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

// The operator selects an explicit audience. Do not redirect failed
// organizational sign-ins to a personal account or vice versa.
pub(super) fn authority(tenant: &str, delegated: bool) -> Result<String, &'static str> {
    let guid = tenant.len() == 36
        && tenant.bytes().enumerate().all(|(i, b)| {
            if matches!(i, 8 | 13 | 18 | 23) {
                b == b'-'
            } else {
                b.is_ascii_hexdigit()
            }
        });
    if !guid && !(delegated && tenant == "consumers") {
        return Err("Expected a tenant GUID or consumers for personal delegated access");
    }
    Ok(format!(
        "https://login.microsoftonline.com/{tenant}/oauth2/v2.0"
    ))
}

#[test]
fn personal_accounts_require_explicit_delegation() {
    assert_eq!(
        authority("consumers", true).unwrap(),
        "https://login.microsoftonline.com/consumers/oauth2/v2.0"
    );
    assert!(authority("consumers", false).is_err());
    for invalid in [
        "",
        "common",
        "organizations",
        "consumers/../common",
        "consumers?x",
        "consumers#",
    ] {
        assert!(authority(invalid, true).is_err());
    }
}
