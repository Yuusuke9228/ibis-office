// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

use ibis_vba::Host;

#[test]
fn japanese_vba_date_pictures_render_era_and_localized_tokens() {
    struct Japanese;
    impl Host for Japanese {
        fn comparison_locale(&self) -> Option<&str> {
            Some("ja-JP")
        }
    }

    let source = include_str!("fixtures/japanese_date_picture_parity.bas");
    let result = ibis_vba::parse_module(source)
        .unwrap()
        .load()
        .unwrap()
        .invoke_with_host("ProbeJapaneseDatePictures", &[], &mut Japanese)
        .unwrap();
    assert_eq!(
        result.immediate_output,
        [
            "平成31|令和01",
            "S64|H1",
            "大15|昭1",
            "明治45|大正1",
            "日 日曜日 4月|R4 (2022)",
            "g e a o",
            if cfg!(windows) {
                "Sun Sunday Apr April"
            } else {
                "日 日曜日 4月 4月"
            },
        ],
    );
}
