//! OM20 metadata regressions: the declared profile is distinct from full Excel parity.
use gridcraft_engine::Session;
use gridcraft_vba::{Action, Bridge, Ide, Mode};
type R = Result<(), Box<dyn std::error::Error>>;
#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn reference_metadata_uses_the_live_nominal_set() -> R {
    let metadata = gridcraft_vba::reference_metadata()?;
    let libraries = metadata.as_array().ok_or("metadata")?;
    for (library, expected) in [("Excel", "Worksheet"), ("Excel", "CellControl"), ("Office", "DocumentProperties"), ("Office", "TextRange2")] {
        let entry = libraries.iter().find(|l| l["library"] == library).ok_or("library")?;
        assert_eq!(entry["available"], true);
        assert!(entry["types"].as_array().ok_or("types")?.iter().any(|t| t["name"] == expected && t["kind"] == "object"));
    }
    let replace = gridcraft_vba::member_descriptors().into_iter().find(|d| d.owner == "Range" && d.name == "Replace").ok_or("Replace descriptor")?;
    assert!(replace.signature.contains("FormulaVersion As Variant"));
    assert!(!replace.signature.contains("XlReplaceFormula"));
    Ok(())
}
#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn forecast_metadata_and_replace_variant_binding_are_usable() -> R {
    let mut s = Session::new();
    s.new_workbook();
    let mut b = Bridge::new(&s)?;
    let mut ide = Ide::new();
    ide.add_module(
        "Profile.bas",
        r#"Option Explicit
Sub Main()
Dim aggregation As XlForecastAggregation
Dim chartType As XlForecastChartType
Dim completion As XlForecastDataCompletion
Dim actual As Long, ignored As Boolean
aggregation=xlForecastAggregationMin
chartType=xlForecastChartTypeColumn
completion=xlForecastDataCompletionZeros
If aggregation<>6 Or chartType<>1 Or completion<>0 Then Err.Raise 5
If xlForecastAggregationSum<>7 Or xlForecastDataCompletionInterpolate<>1 Then Err.Raise 5
On Error Resume Next
ignored=Range("A1").Replace("x","y",FormulaVersion:=1)
actual=Err.Number
Err.Clear
On Error GoTo 0
If actual<>1004 Then Err.Raise 5
End Sub"#,
    )?;
    b.configure(&mut ide)?;
    b.dispatch(&mut s, &mut ide, Action::Run)?;
    for _ in 0..1000 {
        b.tick(&mut s, &mut ide)?;
        if !matches!(ide.mode(), Mode::Running | Mode::Waiting) {
            break;
        }
    }
    assert_eq!(ide.mode(), Mode::Completed, "{:?}", ide.diagnostics);
    Ok(())
}

#[cfg_attr(all(target_arch = "wasm32", target_os = "unknown"), wasm_bindgen_test::wasm_bindgen_test)]
#[cfg_attr(not(all(target_arch = "wasm32", target_os = "unknown")), test)]
fn calculator_members_are_discoverable_on_both_receivers_without_shadowing_native_properties() {
    use gridcraft_vba::{CompatibilityStatus, catalog, compatibility};
    let members = catalog()
        .into_iter()
        .filter(|m| m.supported)
        .map(|m| ((m.owner, m.name.to_ascii_uppercase()), m.signature))
        .collect::<std::collections::BTreeMap<_, _>>();
    for name in gridcraft_engine::functions::all().iter().map(|f| f.name).chain(gridcraft_engine::calc::SPECIAL_FUNCTIONS.iter().copied()) {
        let member = name.replace('.', "_");
        for owner in ["Application", "WorksheetFunction"] {
            let signature = members.get(&(owner.to_owned(), member.clone()));
            if name.starts_with("CUBE")
                || matches!(
                    name,
                    "FILTERXML" | "WEBSERVICE" | "RTD" | "LET" | "LAMBDA" | "MAP" | "BYROW" | "BYCOL" | "REDUCE" | "SCAN" | "MAKEARRAY" | "ISOMITTED"
                )
            {
                assert!(signature.is_none(), "{owner}.{member}");
            } else if owner == "Application" && matches!(name, "ROWS" | "COLUMNS" | "SHEETS") {
                assert!(signature.is_some_and(|s| s.starts_with("Property ")), "{owner}.{member}");
            } else {
                assert!(signature.is_some_and(|s| s.starts_with("Function ")), "{owner}.{member}");
            }
        }
    }
    for owner in ["Application", "WorksheetFunction"] {
        let finding = compatibility(Some(owner), "xLoOkUp");
        assert_eq!(finding.status, CompatibilityStatus::Supported);
        let signature = finding.signature.unwrap();
        assert!(signature.contains("Arg3 As Variant, Optional Arg4 As Variant"));
        assert!(signature.ends_with("Optional Arg6 As Variant) As Variant"));
        assert_eq!(compatibility(Some(owner), "Binom_Dist_Range").status, CompatibilityStatus::Supported);
    }
}
