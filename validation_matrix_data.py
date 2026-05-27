"""Structured source data for the UPS lithium validation workbook.

The workbook generator imports this file so the Excel matrix can be rebuilt
without hand-editing cells. Keep formulas as Excel formulas using defined names
from the Configuration Inputs sheet.
"""

from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple


@dataclass(frozen=True)
class InputParam:
    category: str
    key: str
    label: str
    value: Any = ""
    unit: str = ""
    source: str = ""
    comment: str = ""
    formula: Optional[str] = None
    aliases: Sequence[str] = field(default_factory=tuple)
    validation: Optional[str] = None


@dataclass(frozen=True)
class MatrixRow:
    section: str
    test_id: str
    name: str
    source_ref: str
    applies: str
    classification: str
    procedure: str
    criteria: str
    evidence: str
    source_files: Sequence[str]
    linked_checklist: str = ""
    notes: str = ""


@dataclass(frozen=True)
class InspectionItem:
    section: str
    item_id: str
    parent_id: str
    item: str
    source_ref: str
    procedure: str
    criteria: str
    source_files: Sequence[str]


@dataclass(frozen=True)
class SourceDocument:
    file_name: str
    role: str
    extraction_anchor: str
    source_revision: str = ""
    source_date: str = ""
    local_source_note: str = ""


@dataclass(frozen=True)
class OpenItem:
    item: str
    why: str
    proposed_resolution: str
    owner: str = "Engineering"


@dataclass(frozen=True)
class HandoffSheet:
    sheet: str
    purpose: str
    key_fields: str


@dataclass(frozen=True)
class TestEquipmentItem:
   equipment_id: str
   equipment_type: str
   used_by: str
   range_accuracy: str = ""
   notes: str = ""


@dataclass(frozen=True)
class SnmpOid:
    group: str
    oid: str
    name: str
    cmd: str
    variable: str
    status: str
    trap: str
    notes: str = ""


@dataclass(frozen=True)
class SnmpTestRow:
    section: str
    test_id: str
    name: str
    applies: str
    procedure: str
    criteria: str
    evidence: str
    oid_scope: str = ""
    notes: str = ""


@dataclass(frozen=True)
class PrerequisiteGate:
    gate_id: str
    gate: str
    purpose: str
    applies_to: str
    required_evidence: str
    linked_test_ids: str
    owner: str = "Engineering"
    notes: str = ""


@dataclass(frozen=True)
class CriticalComponentTemplate:
    component_id: str
    subsystem: str
    location: str = ""
    max_rated_temp_c: str = ""
    sensor_id: str = ""
    sensor_location: str = ""
    airflow_orientation: str = ""
    ambient_derating_method: str = ""
    worst_case_state: str = ""
    required_margin_c: str = ""
    evidence_reference: str = ""
    notes: str = ""


@dataclass(frozen=True)
class ExternalLimitReference:
    reference_id: str
    standard: str
    affected_rows: str
    figure_table_method: str
    limit_scope: str
    digitized_status: str
    required_attachment: str
    owner: str = "Engineering"
    notes: str = ""


@dataclass(frozen=True)
class ExecutionInfo:
    primary_measured_quantity: str = ""
    lower_limit: str = ""
    upper_limit: str = ""
    unit: str = ""
    limit_source: str = ""
    operating_mode: str = ""
    subsystem_under_stress: str = ""
    setup_lock_fields: str = ""
    prerequisite_gate_id: str = ""


FormulaPart = Tuple[str, str, str]


def L(text: str) -> FormulaPart:
    return ("literal", text, "")


def X(expr: str) -> FormulaPart:
    return ("expr", expr, "")


def F(expr: str, fmt: str = "0.0") -> FormulaPart:
    return ("format", expr, fmt)


def NL() -> FormulaPart:
    return X("CHAR(10)")


def _quote(text: str) -> str:
    return '"' + text.replace('"', '""') + '"'


def tf(*parts: FormulaPart) -> str:
    """Return an Excel text formula assembled from literal/expression parts."""
    rendered: List[str] = []
    for kind, value, fmt in parts:
        if kind == "literal":
            rendered.append(_quote(value))
        elif kind == "expr":
            rendered.append(value)
        elif kind == "format":
            rendered.append(f'TEXT({value},"{fmt}")')
        else:
            raise ValueError(f"Unknown formula part kind: {kind}")
    return "=" + "&".join(rendered)


def _excel_number_list(values: Sequence[float]) -> str:
    return ",".join(f"{value:g}" for value in values)


def inrush_curve_formula(points: Sequence[Tuple[float, float]]) -> str:
    """Return a log-log interpolated Excel lookup formula for Figure 27 points."""
    power_points = _excel_number_list([point[0] for point in points])
    ratio_points = _excel_number_list([point[1] for point in points])
    return (
        f"=LET(p,inrush_input_power_kw,x,{{{power_points}}},y,{{{ratio_points}}},"
        "n,COLUMNS(x),p2,MAX(p,INDEX(x,1,1)),i,MIN(MATCH(p2,x,1),n-1),"
        'IF(p<1,"",IF(p2>=INDEX(x,1,n),INDEX(y,1,n),'
        "EXP(LN(INDEX(y,1,i))+(LN(p2)-LN(INDEX(x,1,i)))"
        "*(LN(INDEX(y,1,i+1))-LN(INDEX(y,1,i)))"
        "/(LN(INDEX(x,1,i+1))-LN(INDEX(x,1,i)))))))"
    )


SOURCE_DOCUMENTS: List[SourceDocument] = [
    SourceDocument("MIL-DTL-24765B.pdf", "Primary UPS first article and conformance validation source.", "Section 4.2, Table II; requirement sections 3.x; methods 4.5 and 4.6.x.", "MIL-DTL-24765B(NAVY)", "18 October 2016", "Local PDF cover page; verify official current revision before release."),
    SourceDocument("MIL-STD-1399-SECT-300_PART-1.pdf", "Shipboard electric power interface limits and compliance methods.", "Table II characteristics, Table I compliance mapping, sections 4.3, 5.2, and 5.3.", "MIL-STD-1399 Section 300, Part 1", "25 September 2018", "Local PDF cover page; verify official current revision before release."),
    SourceDocument("surge_current_limits_tables.md", "Digitized Type II/III inrush-current ratio lookup source.", "MIL-STD-1399 Figure 27 approximate curve points by ship power type and input voltage.", "Repo digitization", "", "Local markdown approximation; retain digitization traceability."),
    SourceDocument("NAVSEA S9310-AQ-SAF-010.PDF", "Lithium battery safety review and rechargeable lithium abuse-test criteria.", "Sections 1.2, 1.4, 1.5, 2.2.2, 2.3, and 2.3.7.", "S9310-AQ-SAF-010", "19 August 2004", "Local PDF cover page; verify official current revision before release."),
    SourceDocument("FM00038L.xlsx", "Example UPS/PDC parameter source for defaults and workbook configuration inputs.", "Unit Spec worksheet.", "Local example PDC", "", "Example source only; product-specific PDC must replace placeholders before execution."),
    SourceDocument("snmp-and-rfc1628.md", "SNMP/RFC 1628 UPS-MIB OID coverage and firmware mapping source.", "RFC 1628 OID coverage map, active alarm/trap OIDs, control OIDs, not-implemented OIDs, and polling latency notes.", "Repo firmware/OID analysis", "", "Local markdown source; reconcile with target SNMP card firmware before execution."),
    SourceDocument("MIL-DTL-901_E.pdf", "Referenced shock acceptance report source when shock is outside matrix numeric scope.", "Class I, Type A, Grade A shock report.", "MIL-DTL-901E", "20 June 2017", "Local PDF cover page; detailed limits remain attachment/report controlled."),
    SourceDocument("MIL-STD-167-1 Rev A.pdf", "Referenced vibration procedure and report source.", "Type I vibration procedure/report.", "MIL-STD-167-1A", "2 November 2005", "Local PDF cover page; detailed limits remain attachment/report controlled."),
    SourceDocument("MIL-STD-461_G.pdf", "Referenced EMI/EMC procedure and report source.", "Applicable CE/CS/RE/RS test reports.", "MIL-STD-461G", "11 December 2015", "Local PDF cover page; detailed limits remain attachment/report controlled."),
    SourceDocument("MIL-STD-810H.pdf", "Referenced environmental method source.", "Humidity and environmental method reports.", "MIL-STD-810H", "31 January 2019", "Local PDF cover page; detailed limits remain attachment/report controlled."),
    SourceDocument("UL60950-1_Validation_Tests.md", "UL 60950-1 (RD) and UL 1778 5th Ed. UPS validation test plan source.", "Part A T-01..T-35 (UL 60950-1) and Part B U-01..U-25 (UL 1778) test procedures and pass/fail criteria.", "UL 1778 5th Ed. with UL 60950-1 RD", "UL 1778 reprinted April 3, 2024 per local markdown", "Verify exact UL source revision/license record before release."),
]


INPUT_PARAMETERS: List[InputParam] = [
    InputParam("Identity", "ups_model_or_pn", "UPS model or part number", "FAxxxxx / USxxxxx Rev X", "text", "FM00038L", "Editable traceability field."),
    InputParam("Identity", "ups_description", "UPS description", "2500 W, 115 Vac 60 Hz isolated input/output, 4U18", "text", "FM00038L", "Editable description used in reports."),
    InputParam("Identity", "ship_power_type", "Ship power type", "Type I", "text", "MIL-STD-1399", "Default is Type I 115 V / 60 Hz per FM00038L.", validation="Type I,Type II,Type III"),
    InputParam("Identity", "platform", "Platform", "Surface ship", "text", "NAVSEA S9310", "Drives lithium vent/flame acceptance rules.", validation="Surface ship,Submarine,Aircraft,Land"),
    InputParam("Identity", "mce_required", "Mission critical equipment continuity required", "Yes", "Yes/No", "Acquisition docs", "Controls 1399 emergency-interruption acceptance.", validation="Yes,No"),
    InputParam("Input Power", "V_nominal", "Nominal input/user voltage", 115, "V rms", "FM00038L / MIL-STD-1399", "Defined-name anchor for voltage formulas.", aliases=("input_voltage_nominal_v", "nominal_user_voltage_v")),
    InputParam("Input Power", "F_nominal", "Nominal input/user frequency", 60, "Hz", "FM00038L / MIL-STD-1399", "Defined-name anchor for frequency formulas.", aliases=("input_frequency_nominal_hz", "nominal_frequency_hz")),
    InputParam("Input Power", "input_voltage_tolerance_neg_pct", "PDC input voltage negative tolerance", 12, "percent", "FM00038L", "Used for PDC low-line setup."),
    InputParam("Input Power", "input_voltage_tolerance_pos_pct", "PDC input voltage positive tolerance", 12, "percent", "FM00038L", "Used for PDC high-line setup."),
    InputParam("Input Power", "input_voltage_low_v", "PDC low-line input voltage", "", "V rms", "Formula", "V_nominal x (1 - tolerance).", formula="=V_nominal*(1-input_voltage_tolerance_neg_pct/100)"),
    InputParam("Input Power", "input_voltage_high_v", "PDC high-line input voltage", "", "V rms", "Formula", "V_nominal x (1 + tolerance).", formula="=V_nominal*(1+input_voltage_tolerance_pos_pct/100)"),
    InputParam("Input Power", "input_frequency_tolerance_hz", "PDC input frequency tolerance", 5, "Hz", "FM00038L", "+/- tolerance around nominal."),
    InputParam("Input Power", "input_frequency_low_hz", "PDC low input frequency", "", "Hz", "Formula", "Nominal minus tolerance.", formula="=F_nominal-input_frequency_tolerance_hz"),
    InputParam("Input Power", "input_frequency_high_hz", "PDC high input frequency", "", "Hz", "Formula", "Nominal plus tolerance.", formula="=F_nominal+input_frequency_tolerance_hz"),
    InputParam("Input Power", "input_type", "Input type", "AC", "text", "FM00038L", "AC input populated; DC input is N/A.", validation="AC,DC"),
    InputParam("Output Power", "output_power_w", "Rated output power", 2500, "W", "FM00038L", "Changing this cell updates load setpoints."),
    InputParam("Output Power", "power_factor_lag", "Rated lagging power factor", 0.8, "PF", "MIL-DTL-24765B", "Default AC load PF for UPS tests."),
    InputParam("Output Power", "unity_power_factor", "Unity power factor", 1.0, "PF", "MIL-DTL-24765B", "Used by overcurrent and rating checks."),
    InputParam("Output Power", "V_out_nominal", "Nominal AC output voltage", 115, "V rms", "FM00038L", "Defined-name anchor for output voltage formulas.", aliases=("output_voltage_nominal_v",)),
    InputParam("Output Power", "output_voltage_tolerance_pct", "Output voltage steady-state tolerance", 3, "percent", "FM00038L / MIL-DTL-24765B", "+/- steady-state output band."),
    InputParam("Output Power", "output_voltage_low_v", "Output voltage lower pass band", "", "V rms", "Formula", "V_out_nominal x (1 - tolerance).", formula="=V_out_nominal*(1-output_voltage_tolerance_pct/100)"),
    InputParam("Output Power", "output_voltage_high_v", "Output voltage upper pass band", "", "V rms", "Formula", "V_out_nominal x (1 + tolerance).", formula="=V_out_nominal*(1+output_voltage_tolerance_pct/100)"),
    InputParam("Output Power", "F_out_nominal", "Nominal output frequency", 60, "Hz", "FM00038L", "Defined-name anchor for output frequency formulas.", aliases=("output_frequency_nominal_hz",)),
    InputParam("Output Power", "output_frequency_tolerance_pct", "Output frequency tolerance", 1, "percent", "MIL-DTL-24765B", "+/- steady-state output frequency band."),
    InputParam("Output Power", "output_frequency_low_hz", "Output frequency lower pass band", "", "Hz", "Formula", "F_out_nominal x (1 - tolerance).", formula="=F_out_nominal*(1-output_frequency_tolerance_pct/100)"),
    InputParam("Output Power", "output_frequency_high_hz", "Output frequency upper pass band", "", "Hz", "Formula", "F_out_nominal x (1 + tolerance).", formula="=F_out_nominal*(1+output_frequency_tolerance_pct/100)"),
    InputParam("Output Power", "output_dc_voltage_v", "Nominal DC output voltage", 28, "VDC", "FM00038L", "Secondary DC output if applicable."),
    InputParam("Output Power", "output_dc_tolerance_pct", "DC output tolerance", 3, "percent", "MIL-DTL-24765B", "Default DC output regulation band."),
    InputParam("Output Power", "rated_current_a", "Calculated AC rated output current", "", "A rms", "Formula", "Watts divided by V and PF.", formula="=output_power_w/(V_out_nominal*power_factor_lag)"),
    InputParam("Output Power", "load_sweep_pct_csv", "Load sweep list", "0,15,25,50,70,75,100,110,125,200,230,250", "percent", "User request", "Used by matrix row instructions."),
    InputParam("Size/Weight", "max_width_in", "Maximum installed width", "", "in", "PDC/acquisition envelope", "Product-specific numeric envelope for UPS-24765-002 and INS-SIZE-001."),
    InputParam("Size/Weight", "max_depth_in", "Maximum installed depth", "", "in", "PDC/acquisition envelope", "Product-specific numeric envelope for UPS-24765-002 and INS-SIZE-002."),
    InputParam("Size/Weight", "max_height_in", "Maximum installed height", "", "in", "PDC/acquisition envelope", "Product-specific numeric envelope for UPS-24765-002 and INS-SIZE-003."),
    InputParam("Size/Weight", "max_ups_only_weight_lb", "Maximum UPS-only weight", "", "lb", "PDC/acquisition envelope", "Product-specific weight limit for INS-SIZE-004.", aliases=("max_weight_lb",)),
    InputParam("Size/Weight", "max_ups_battery_weight_lb", "Maximum UPS plus battery weight", "", "lb", "PDC/acquisition envelope", "Product-specific combined UPS+battery limit for INS-SIZE-005."),
    InputParam("Size/Weight", "cog_x_min_in", "CoG X minimum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope minimum X."),
    InputParam("Size/Weight", "cog_x_max_in", "CoG X maximum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope maximum X."),
    InputParam("Size/Weight", "cog_y_min_in", "CoG Y minimum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope minimum Y."),
    InputParam("Size/Weight", "cog_y_max_in", "CoG Y maximum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope maximum Y."),
    InputParam("Size/Weight", "cog_z_min_in", "CoG Z minimum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope minimum Z."),
    InputParam("Size/Weight", "cog_z_max_in", "CoG Z maximum", "", "in", "PDC/acquisition envelope", "Product-specific CoG envelope maximum Z."),
    InputParam("Size/Weight", "cog_reference_origin", "CoG reference origin", "", "text", "PDC/acquisition envelope", "Define the drawing/datums used for CoG X/Y/Z limits."),
    InputParam("1399 Inrush", "inrush_input_power_kw", "User equipment input power rating for inrush", "", "kW", "Formula / surge_current_limits_tables.md", "MIL-STD-1399 Figure 27 is based on input power rating; replace this default formula if approved input kW differs from output_power_w.", formula="=output_power_w/1000"),
    InputParam("1399 Inrush", "inrush_limit_type_iii_115_ratio", "Type III 115 V inrush ratio limit", "", "ratio", "surge_current_limits_tables.md", "Figure 27 Type III 115 Vrms curve, log-log interpolated between digitized points.", formula=inrush_curve_formula(((1, 5.65), (2, 5.65), (2.5, 5.65), (3, 4.4), (5, 3.0), (7, 2.3), (10, 1.8), (15, 1.4), (20, 1.2), (30, 1.0)))),
    InputParam("1399 Inrush", "inrush_limit_type_ii_115_ratio", "Type II 115 V inrush ratio limit", "", "ratio", "surge_current_limits_tables.md", "Figure 27 Type II 115 Vrms curve, log-log interpolated between digitized points.", formula=inrush_curve_formula(((1, 7.0), (2, 7.0), (2.5, 7.0), (3, 5.5), (5, 3.8), (7, 2.9), (10, 2.2), (15, 1.7), (20, 1.4), (30, 1.1), (40, 1.0)))),
    InputParam("1399 Inrush", "inrush_limit_type_iii_440_ratio", "Type III 440 V inrush ratio limit", "", "ratio", "surge_current_limits_tables.md", "Figure 27 Type III 440 Vrms curve, log-log interpolated between digitized points.", formula=inrush_curve_formula(((1, 7.0), (20, 7.0), (25, 7.0), (30, 5.5), (50, 3.3), (70, 2.4), (100, 1.8), (150, 1.3), (200, 1.05), (220, 1.0)))),
    InputParam("1399 Inrush", "inrush_limit_type_ii_440_ratio", "Type II 440 V inrush ratio limit", "", "ratio", "surge_current_limits_tables.md", "Figure 27 Type II 440 Vrms curve, log-log interpolated between digitized points.", formula=inrush_curve_formula(((1, 8.4), (20, 8.4), (25, 8.4), (30, 6.8), (50, 4.3), (70, 3.1), (100, 2.3), (150, 1.6), (200, 1.3), (300, 1.1), (500, 1.0)))),
    InputParam("1399 Inrush", "inrush_limit_ratio", "Selected inrush ratio limit", "", "ratio", "surge_current_limits_tables.md", "Automatically selects the Type II/III Figure 27 limit from ship_power_type and V_nominal; Type I remains report/curve controlled.", formula='=IF(ship_power_type="Type II",IF(V_nominal<=115,inrush_limit_type_ii_115_ratio,inrush_limit_type_ii_440_ratio),IF(ship_power_type="Type III",IF(V_nominal<=115,inrush_limit_type_iii_115_ratio,inrush_limit_type_iii_440_ratio),""))'),
    InputParam("1399 Inrush", "inrush_curve_source", "Selected inrush curve source", "", "text", "surge_current_limits_tables.md", "Describes which inrush curve is active for the configured ship_power_type and V_nominal.", formula='=IF(inrush_input_power_kw<1,"No requirement below 1 kW",IF(ship_power_type="Type I","Type I Figure 26 (not digitized)",IF(OR(ship_power_type="Type II",ship_power_type="Type III"),ship_power_type&IF(V_nominal<=115," 115 V Figure 27"," 440 V Figure 27"),"Unsupported ship power type")))'),
    InputParam("1399 Voltage", "avg_voltage_tolerance_pct", "Average line voltage tolerance", 5, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Voltage", "single_line_voltage_tolerance_pct", "Single line voltage tolerance", 7, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Voltage", "max_steady_voltage_departure_pct", "Maximum steady voltage departure", 8, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Voltage", "voltage_transient_tolerance_pct", "Voltage transient tolerance", 16, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Voltage", "V_transient_high", "Voltage transient high", "", "V rms", "Formula", "V_nominal x 1.16.", formula="=V_nominal*1.16"),
    InputParam("1399 Voltage", "V_transient_low", "Voltage transient low", "", "V rms", "Formula", "V_nominal x 0.84.", formula="=V_nominal*0.84"),
    InputParam("1399 Voltage", "worst_case_voltage_pct", "Worst-case voltage excursion", 20, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Voltage", "V_worst_high", "Worst-case voltage high", "", "V rms", "Formula", "V_nominal x 1.20.", formula="=V_nominal*1.20"),
    InputParam("1399 Voltage", "V_worst_low", "Worst-case voltage low", "", "V rms", "Formula", "V_nominal x 0.80.", formula="=V_nominal*0.80"),
    InputParam("1399 Voltage", "emergency_voltage_high_pct", "Emergency high voltage excursion", 35, "percent", "MIL-STD-1399 Table II", "+35 percent default."),
    InputParam("1399 Voltage", "emergency_voltage_low_pct", "Emergency low voltage excursion", -100, "percent", "MIL-STD-1399 Table II", "-100 percent input interruption default."),
    InputParam("1399 Voltage", "V_emergency_high", "Emergency voltage high", "", "V rms", "Formula", "V_nominal x 1.35.", formula="=V_nominal*1.35"),
    InputParam("1399 Voltage", "V_emergency_low", "Emergency voltage low", "", "V rms", "Formula", "V_nominal x 0.00.", formula="=MAX(0,V_nominal*(1+emergency_voltage_low_pct/100))"),
    InputParam("1399 Voltage", "voltage_recovery_limit_s", "Voltage/frequency recovery limit", 2, "s", "MIL-STD-1399 Table II", "Type I recovery time."),
    InputParam("1399 Voltage", "emergency_high_duration_s", "Emergency high-voltage duration", 120, "s", "MIL-STD-1399 Table II", "Type I upper excursion duration."),
    InputParam("1399 Voltage", "emergency_voltage_low_duration_s", "Emergency low-voltage duration", 120, "s", "MIL-STD-1399 Table II", "Type I lower excursion duration."),
    InputParam("1399 Frequency", "frequency_tolerance_pct", "Frequency steady-state tolerance", 3, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Frequency", "frequency_modulation_limit_pct", "Frequency modulation limit", 0.5, "percent", "MIL-STD-1399 / MIL-DTL-24765B", "Numeric output modulation limit."),
    InputParam("1399 Frequency", "frequency_transient_tolerance_pct", "Frequency transient tolerance", 4, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Frequency", "F_transient_high", "Frequency transient high", "", "Hz", "Formula", "F_nominal x 1.04.", formula="=F_nominal*1.04"),
    InputParam("1399 Frequency", "F_transient_low", "Frequency transient low", "", "Hz", "Formula", "F_nominal x 0.96.", formula="=F_nominal*0.96"),
    InputParam("1399 Frequency", "worst_case_frequency_pct", "Worst-case frequency excursion", 5.5, "percent", "MIL-STD-1399 Table II", "Type I default."),
    InputParam("1399 Frequency", "F_worst_high", "Worst-case frequency high", "", "Hz", "Formula", "F_nominal x 1.055.", formula="=F_nominal*1.055"),
    InputParam("1399 Frequency", "F_worst_low", "Worst-case frequency low", "", "Hz", "Formula", "F_nominal x 0.945.", formula="=F_nominal*0.945"),
    InputParam("1399 Frequency", "emergency_frequency_high_pct", "Emergency high frequency excursion", 12, "percent", "MIL-STD-1399 Table II", "+12 percent default."),
    InputParam("1399 Frequency", "emergency_frequency_low_pct", "Emergency low frequency excursion", -100, "percent", "MIL-STD-1399 Table II", "-100 percent input loss default."),
    InputParam("1399 Frequency", "F_emergency_high", "Emergency frequency high", "", "Hz", "Formula", "F_nominal x 1.12.", formula="=F_nominal*1.12"),
    InputParam("1399 Frequency", "F_emergency_low", "Emergency frequency low", "", "Hz", "Formula", "Zero frequency during interruption.", formula="=MAX(0,F_nominal*(1+emergency_frequency_low_pct/100))"),
    InputParam("1399 Frequency", "frequency_recovery_limit_s", "Frequency recovery limit", 2, "s", "MIL-STD-1399 Table II", "Type I recovery time."),
    InputParam("Spike", "spike_peak_v", "Input spike peak voltage", "", "Vp", "Formula", "1000 Vp for 115 V; 2500 Vp for 440 V.", formula="=IF(V_nominal<=115,1000,2500)"),
    InputParam("Spike", "spike_rise_us", "Spike rise time", 0.5, "us", "MIL-STD-1399", "User-requested default."),
    InputParam("Spike", "spike_width_us", "Spike width", 10, "us", "MIL-STD-1399", "User-requested default."),
    InputParam("Time Limits", "tr_ms", "Emergency t_r interruption", 70, "ms", "MIL-STD-1399", "Use 70 ms when unknown."),
    InputParam("Time Limits", "ts_s", "Emergency t_s interruption", 120, "s", "MIL-STD-1399", "Use 2 min when unknown."),
    InputParam("Time Limits", "transfer_time_limit_ms", "UPS transfer time limit", 1, "ms", "MIL-DTL-24765B", "Automatic source transfer limit."),
    InputParam("Time Limits", "recovery_band_ms", "Output recovery to regulation band", 5, "ms", "MIL-DTL-24765B", "Load-step recovery limit."),
    InputParam("Output Quality", "transient_deviation_pct_limit", "Transient output deviation limit", 5, "percent", "MIL-DTL-24765B", "Maximum output voltage transient."),
    InputParam("Output Quality", "transient_deviation_v_limit", "Transient output deviation limit", "", "V", "Formula", "V_out_nominal x 5 percent.", formula="=V_out_nominal*transient_deviation_pct_limit/100"),
    InputParam("Output Quality", "voltage_modulation_limit_pct", "Output voltage modulation limit", 1, "percent", "MIL-DTL-24765B", "Amplitude modulation limit."),
    InputParam("Output Quality", "voltage_modulation_v_limit", "Output voltage modulation limit", "", "V", "Formula", "V_out_nominal x modulation percent.", formula="=V_out_nominal*voltage_modulation_limit_pct/100"),
    InputParam("Output Quality", "frequency_modulation_hz_limit", "Output frequency modulation limit", "", "Hz", "Formula", "F_out_nominal x modulation percent.", formula="=F_out_nominal*frequency_modulation_limit_pct/100"),
    InputParam("Output Quality", "thd_limit_pct", "Output voltage THD limit", 5, "percent", "MIL-DTL-24765B / MIL-STD-1399", "Maximum THD."),
    InputParam("Output Quality", "single_harmonic_limit_pct", "Single harmonic limit", 3, "percent", "MIL-DTL-24765B / MIL-STD-1399", "Maximum single harmonic."),
    InputParam("Output Quality", "single_harmonic_v_limit", "Single harmonic RMS voltage limit", "", "V", "Formula", "V_out_nominal x 3 percent.", formula="=V_out_nominal*single_harmonic_limit_pct/100"),
    InputParam("Output Quality", "phase_spike_limit_pct", "Output phase-to-phase spike limit", 3, "percent", "MIL-DTL-24765B", "Peak-to-peak output spike limit."),
    InputParam("Output Quality", "phase_angle_nominal_deg", "Three-phase displacement nominal", 120, "deg", "MIL-DTL-24765B", "Nominal phase angle."),
    InputParam("Output Quality", "phase_angle_tolerance_deg", "Three-phase displacement tolerance", 1, "deg", "MIL-DTL-24765B", "+/- tolerance."),
    InputParam("Output Quality", "voltage_balance_limit_pct", "Balanced-load voltage difference limit", 1, "percent", "MIL-DTL-24765B", "Balanced three-phase output voltage difference."),
    InputParam("Output Quality", "unbalanced_voltage_variation_pct", "Unbalanced-load voltage variation limit", 2, "percent", "MIL-DTL-24765B", "Unbalanced load variation."),
    InputParam("Overcurrent", "overcurrent_110_pct", "Indefinite overload point", 110, "percent", "User request / MIL-DTL", "110 percent must operate indefinitely."),
    InputParam("Overcurrent", "overcurrent_125_pct", "Overload timing point", 125, "percent", "MIL-DTL-24765B", "Measure bypass/shutdown timing."),
    InputParam("Overcurrent", "overcurrent_200_pct", "Short-duration overload point", 200, "percent", "User request / MIL-DTL", "200 percent for at least 100 ms."),
    InputParam("Overcurrent", "overcurrent_230_pct", "Current limiting point", 230, "percent", "MIL-DTL-24765B", "UPS may current-limit to 230 percent."),
    InputParam("Overcurrent", "overcurrent_250_pct", "Extreme overload point", 250, "percent", "User request / MIL-DTL", "250 percent limited behavior."),
    InputParam("Overcurrent", "overcurrent_200_duration_ms", "200 percent overload minimum duration", 100, "ms", "User request / MIL-DTL", "Minimum withstand time."),
    InputParam("Overcurrent", "overcurrent_transient_limit_pct", "Overcurrent output transient limit", 6, "percent", "MIL-DTL-24765B", "Transient limit during overload behavior."),
    InputParam("Grounding/Leakage", "MIL1399_30mA", "MIL-STD-1399 line-to-ground current limit", 30, "mA", "MIL-STD-1399 5.2.4", "Per line-to-ground fundamental current."),
    InputParam("Grounding/Leakage", "PDC_5mA", "PDC leakage current limit", 5, "mA", "FM00038L", "Input max leakage current to ground.", aliases=("input_leakage_limit_ma",)),
    InputParam("Grounding/Leakage", "governing_leakage_limit_ma", "Governing leakage current limit", "", "mA", "Formula", "Strictest of 1399 and PDC limits.", formula="=MIN(MIL1399_30mA,PDC_5mA)"),
    InputParam("Grounding/Leakage", "line_to_ground_cap_limit_60hz_uf", "Line-to-ground capacitance limit at 60 Hz", 0.1, "uF", "MIL-STD-1399", "Per line."),
    InputParam("Grounding/Leakage", "line_to_ground_cap_limit_400hz_uf", "Line-to-ground capacitance limit at 400 Hz", 0.02, "uF", "MIL-STD-1399", "Per line."),
    InputParam("Grounding/Leakage", "cap_balance_limit_pct", "Capacitance balance tolerance", 10, "percent", "MIL-STD-1399", "Line-to-ground capacitance balance."),
    InputParam("Grounding/Leakage", "hbi_low_freq_limit_ma", "Human body current low-frequency limit", 5, "mA", "MIL-STD-1399 5.2.5", "Through 700 Hz."),
    InputParam("Grounding/Leakage", "hbi_high_freq_limit_ma", "Human body current high-frequency limit", 70, "mA", "MIL-STD-1399 5.2.5", ">700 Hz and <100 kHz."),
    InputParam("Insulation", "insulation_test_voltage_115_vdc", "Insulation test voltage up to 115 V", 150, "VDC", "MIL-STD-1399", "User-requested default."),
    InputParam("Insulation", "insulation_test_voltage_440_vdc", "Insulation test voltage above 115 V to 440 V", 500, "VDC", "MIL-STD-1399", "User-requested default."),
    InputParam("Insulation", "insulation_test_voltage_vdc", "Selected insulation test voltage", "", "VDC", "Formula", "150 VDC for <=115 V, 500 VDC for >115 V.", formula="=IF(V_nominal<=115,insulation_test_voltage_115_vdc,insulation_test_voltage_440_vdc)"),
    InputParam("Insulation", "insulation_resistance_min_megohm", "Minimum insulation resistance", 10, "Mohm", "MIL-STD-1399", "Measured resistance to ground."),
    InputParam("Insulation", "dielectric_test_voltage_v", "Dielectric withstand test voltage", 1500, "V", "Product/PDC", "Editable product-specific dielectric voltage."),
    InputParam("Construction", "creepage_required_mm", "Required creepage distance", "", "mm", "MIL-DTL-917/design file", "Enter product voltage-class value."),
    InputParam("Construction", "clearance_required_mm", "Required clearance distance", "", "mm", "MIL-DTL-917/design file", "Enter product voltage-class value."),
    InputParam("Construction", "wire_tie_spacing_limit_in", "Wire-tie maximum spacing", 6, "in", "Inspection checklist", "Granular inspection limit."),
    InputParam("Construction", "cable_bend_radius_multiplier", "Minimum cable bend radius", 4, "x OD", "Inspection checklist", "Granular inspection limit."),
    InputParam("Environmental", "operating_temperature_high_c", "High operating temperature", 50, "deg C", "FM00038L / MIL-DTL", "122 deg F / 50 deg C."),
    InputParam("Environmental", "high_temp_duration_hr", "High temperature duration", 120, "hr", "MIL-DTL-24765B", "First article duration."),
    InputParam("Environmental", "incline_angle_deg", "Temporary incline angle", 45, "deg", "MIL-DTL-24765B", "Forward/back/left/right."),
    InputParam("Environmental", "incline_duration_min", "Inclined operation duration per position", 60, "min", "MIL-DTL-24765B", "At rated load."),
    InputParam("Environmental", "acoustic_noise_limit_db", "Airborne noise limit", 65, "dB", "FM00038L", "PDC value; MIL-STD-1474 report may govern."),
    InputParam("Environmental", "efficiency_min_pct", "Minimum efficiency", 90, "percent", "MIL-DTL-24765B", "Editable if contract/PDC imposes different value."),
    InputParam("Battery", "battery_chemistry", "Battery chemistry", "Lithium", "text", "Project default", "Use lithium rows when chemistry includes lithium.", validation="Lithium,Li-ion,LiFePO4,Lead acid,Other"),
    InputParam("Battery", "battery_string_voltage_v", "Battery string voltage", 108, "VDC", "FM00038L", "Editable battery string voltage."),
    InputParam("Battery", "battery_runtime_required_min", "Required battery runtime", 10, "min", "Mission/PDC", "Default placeholder; set by mission category."),
    InputParam("Battery", "battery_low_voltage_threshold_v", "Low-voltage shutdown threshold", "", "VDC", "Product design", "Editable threshold; use approved BMS/charger value."),
    InputParam("Lithium Product Data", "battery_safety_data_package_id", "Battery safety data package ID", "", "text", "Battery SDP", "Required gate input for lithium rows before execution."),
    InputParam("Lithium Product Data", "cell_identity", "Cell manufacturer/model/revision", "", "text", "Battery SDP", "Approved cell identity for lithium safety rows."),
    InputParam("Lithium Product Data", "cell_chemistry", "Cell chemistry", "", "text", "Battery SDP", "Approved lithium cell chemistry."),
    InputParam("Lithium Product Data", "cell_capacity_ah", "Cell rated capacity", "", "Ah", "Battery SDP", "Approved cell capacity; distinct from published pack capacity when applicable."),
    InputParam("Lithium Product Data", "pack_configuration", "Pack/string/module configuration", "", "text", "Battery SDP", "Series/parallel/module configuration under safety review."),
    InputParam("Lithium Product Data", "bms_identity", "BMS part number / hardware revision", "", "text", "Battery SDP", "Approved BMS identity for lithium rows."),
    InputParam("Lithium Product Data", "bms_firmware_version", "BMS firmware version / checksum", "", "text", "Battery SDP", "Approved BMS firmware/configuration for lithium rows."),
    InputParam("Lithium Product Data", "charger_profile_id", "Approved charger profile ID", "", "text", "Battery SDP", "Approved charger profile, voltage/current limits, and termination behavior."),
    InputParam("Lithium", "lithium_peak_pressure_pct_yield", "Peak pressure limit versus yield", 50, "percent", "NAVSEA S9310", "Platform-level passing criterion."),
    InputParam("Lithium", "charge_voltage_max_v", "Maximum charge voltage", "", "VDC", "Battery SDP", "Enter approved maximum charge voltage."),
    InputParam("Lithium", "capacity_published_ah", "Published capacity", "", "Ah", "Battery SDP", "Used by overdischarge/aging tests."),
    InputParam("Lithium", "charge_voltage_multiplier_125", "Overcharge multiplier 1", 1.25, "x", "NAVSEA S9310", "Rechargeable abuse test multiplier."),
    InputParam("Lithium", "charge_voltage_multiplier_150", "Overcharge multiplier 2", 1.5, "x", "NAVSEA S9310", "Rechargeable ESD test multiplier."),
    InputParam("Lithium", "charge_voltage_multiplier_175", "Overcharge multiplier 3", 1.75, "x", "NAVSEA S9310", "Rechargeable ESD test multiplier."),
    InputParam("Lithium", "charge_voltage_multiplier_200", "Overcharge multiplier 4", 2.0, "x", "NAVSEA S9310", "Rechargeable ESD test multiplier."),
    InputParam("Lithium", "discharge_capacity_multiplier", "Overdischarge capacity multiplier", 1.25, "x", "NAVSEA S9310", "Discharge for 1.25 x published capacity."),
    InputParam("Lithium", "lithium_cycle_count", "Rechargeable abuse cycle count", 20, "cycles", "NAVSEA S9310", "Unless termination condition occurs."),
    InputParam("Lithium", "short_resistance_ohm", "Rechargeable short-circuit resistance", 0.02, "ohm", "NAVSEA S9310", "Maximum external short resistance."),
    InputParam("Lithium", "short_duration_hr", "Rechargeable short-circuit duration", 24, "hr", "NAVSEA S9310", "Minimum duration."),
    InputParam("Lithium", "battery_soc_full_pct", "Fully charged SOC", 100, "percent", "NAVSEA S9310", "Initial SOC for abuse tests."),
    InputParam("Lithium", "heating_rate_low_c_per_min", "High-temperature heat rate low", 10, "deg C/min", "NAVSEA S9310", "Lower heating rate bound."),
    InputParam("Lithium", "heating_rate_high_c_per_min", "High-temperature heat rate high", 20, "deg C/min", "NAVSEA S9310", "Upper heating rate bound."),
    InputParam("Lithium", "high_temp_target_c", "Rechargeable high-temperature target", 500, "deg C", "NAVSEA S9310", "Target temperature."),
    InputParam("Lithium", "high_temp_hold_hr", "Rechargeable high-temperature hold", 1, "hr", "NAVSEA S9310", "Hold or until venting."),
    InputParam("Lithium", "current_decrease_pct", "ESD charge current decrease endpoint", 95, "percent", "NAVSEA S9310", "Charge until current decreases by 95 percent."),
    InputParam("Lithium", "aging_capacity_endpoint_pct", "Aging endpoint capacity", 50, "percent", "NAVSEA S9310", "Stop when capacity per discharge below 50 percent original."),
    InputParam("Lithium", "aging_cycle_life_multiplier", "Aging cycle-life multiplier", 0.5, "x", "NAVSEA S9310", "Or 0.5 x rated cycle life, whichever comes first."),
    InputParam("Internal FAT", "adc_tolerance_pct", "ADC tolerance", 2, "percent", "Internal FAT", "Suggested starting threshold."),
    InputParam("Internal FAT", "adc_lsb_tolerance", "ADC LSB tolerance", "", "LSB", "Internal FAT", "Product-specific if larger than percent rule."),
    InputParam("Internal FAT", "voltage_measurement_tolerance_pct", "Voltage measurement tolerance", 1, "percent", "Internal FAT", "Suggested starting threshold."),
    InputParam("Internal FAT", "voltage_measurement_tolerance_v", "Voltage measurement absolute tolerance", 0.5, "V", "Internal FAT", "Use larger of percent/absolute."),
    InputParam("Internal FAT", "power_measurement_tolerance_pct", "Power measurement tolerance", 3, "percent", "Internal FAT", "Suggested starting threshold."),
    InputParam("Internal FAT", "power_measurement_tolerance_w", "Power measurement absolute tolerance", 10, "W", "Internal FAT", "Use larger of percent/absolute."),
    InputParam("Internal FAT", "current_measurement_tolerance_pct", "Current measurement tolerance", 2, "percent", "Internal FAT", "Suggested starting threshold."),
    InputParam("Internal FAT", "current_measurement_tolerance_a", "Current measurement absolute tolerance", 0.1, "A", "Internal FAT", "Use larger of percent/absolute."),
    InputParam("Internal FAT", "pf_tolerance", "Power factor readback tolerance", 0.05, "PF", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "battery_current_tolerance_pct", "Battery current tolerance", 3, "percent", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "battery_current_tolerance_a", "Battery current absolute tolerance", 0.2, "A", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "battery_power_tolerance_pct", "Battery power tolerance", 5, "percent", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "battery_power_tolerance_w", "Battery power absolute tolerance", 20, "W", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "temp_tolerance_c", "Temperature sensor tolerance", 3, "deg C", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "oid_value_tolerance_pct", "SNMP measured value tolerance", 5, "percent", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "runtime_tolerance_pct", "Runtime estimate tolerance", 15, "percent", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "runtime_tolerance_min", "Runtime estimate absolute tolerance", 2, "min", "Internal FAT", "Use larger of percent/absolute."),
    InputParam("Internal FAT", "bypass_transient_limit_pct", "Bypass transient voltage limit", 10, "percent", "Internal FAT", "Suggested threshold unless product differs."),
    InputParam("Internal FAT", "bypass_interruption_limit_ms", "Bypass interruption limit", 1, "ms", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "thermal_margin_min_c", "Minimum thermal margin", 10, "deg C", "Internal FAT", "Editable engineering criterion."),
    InputParam("Internal FAT", "soc_tolerance_pct", "BMS SOC tolerance", 5, "percent", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "cell_voltage_tolerance_mv", "BMS cell-voltage tolerance", 10, "mV", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "cell_temp_tolerance_c", "BMS cell-temperature tolerance", 2, "deg C", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "log_timestamp_tolerance_s", "Event log timestamp tolerance", 2, "s", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "alarm_response_time_s", "Alarm response-time limit", 1, "s", "Internal FAT", "Suggested threshold."),
    InputParam("Internal FAT", "snmp_oid_poll_cycle_limit_s", "SNMP OID poll-cycle limit", 25, "s", "snmp-and-rfc1628.md", "Default worst-case OID staleness from the documented RFC 1628 poll cycle."),
    InputParam("Internal FAT", "snmp_trap_latency_limit_s", "SNMP trap/transition latency limit", 30, "s", "snmp-and-rfc1628.md", "Suggested poll-cycle limit plus margin unless the SNMP card/PDC specifies tighter timing."),
    InputParam("Internal FAT", "snmp_required_oid_list", "Required SNMP OID list", "See snmp-and-rfc1628.md implemented RFC 1628 OID coverage map", "text", "snmp-and-rfc1628.md", "Use numeric OID addresses as test identifiers; serial command keys are not acceptance evidence."),
    InputParam("Maintainability", "mttr_limit_hr", "MTTR limit", 2, "hr", "MIL-DTL-24765B", "Maintainability certification threshold."),
]


# Short aliases used in many rows.
M24765 = "MIL-DTL-24765B.pdf"
M1399 = "MIL-STD-1399-SECT-300_PART-1.pdf"
SURGE_TABLE = "surge_current_limits_tables.md"
NAVSEA = "NAVSEA S9310-AQ-SAF-010.PDF"
M901 = "MIL-DTL-901_E.pdf"
M167 = "MIL-STD-167-1 Rev A.pdf"
M461 = "MIL-STD-461_G.pdf"
M810 = "MIL-STD-810H.pdf"
SNMP = "snmp-and-rfc1628.md"
UL_DOC = "UL60950-1_Validation_Tests.md"


def mr(section: str, test_id: str, name: str, source_ref: str, applies: str,
       classification: str, procedure: str, criteria: str, evidence: str,
       source_files: Sequence[str], linked_checklist: str = "", notes: str = "") -> MatrixRow:
    return MatrixRow(section, test_id, name, source_ref, applies, classification,
                     procedure, criteria, evidence, source_files, linked_checklist, notes)


STANDARD_ROWS: List[MatrixRow] = [
    mr("MIL-DTL-24765B", "UPS-24765-001", "General examination", "Req 3.3; Method 4.5; Table II", "AC and DC", "Standard",
      tf(L("Perform the granular Inspection Checklist rows INS-MECH-001 through INS-MECH-030 at the unit, subassembly, and harness level before powered testing. Record each checklist result, evidence photo/file, and inspector initials.")),
      tf(L("Pass only when every linked INS-MECH row is PASS or approved N/A/DEFERRED, zero unresolved critical nonconformances remain, bend radius >= "), F("cable_bend_radius_multiplier", "0"), L(" x cable OD, and wire-tie spacing <= "), F("wire_tie_spacing_limit_in", "0"), L(" in where used.")),
      "Completed inspection checklist, photos, marked-up drawings, nonconformance log.", [M24765], "INS-MECH-001:INS-MECH-030"),
    mr("MIL-DTL-24765B", "UPS-24765-002", "Size and weight", "Req 3.3.3.1; Method 4.6.1; Table II", "AC and DC", "Standard",
       tf(L("Measure UPS width, depth, height, UPS-only weight, UPS+battery weight, and center of gravity using calibrated tools. Complete INS-SIZE-001 through INS-SIZE-006.")),
       tf(L("Pass when width/depth/height, UPS-only weight, UPS+battery weight, and CoG X/Y/Z are within the numeric Configuration Inputs envelope: max_width_in, max_depth_in, max_height_in, max_ups_only_weight_lb, max_ups_battery_weight_lb, cog_x/y/z min/max, using cog_reference_origin as the drawing datum. Fail any blank required limit, exceeded limit, or unapproved drawing/waiver mismatch.")),
       "Calibrated scale record, dimensional report, CoG calculation.", [M24765], "INS-SIZE-001:INS-SIZE-006"),
    mr("MIL-DTL-24765B", "UPS-24765-003", "Creepage and clearance", "Req 3.3.1; Method 4.6.2; Table II", "AC and DC", "Standard",
       tf(L("With unit deenergized, measure minimum creepage and clearance at AC input, output, DC bus, battery, charger, and control isolation boundaries. Use calibrated scale/optical measurement and record worst case by location.")),
       tf(L("Pass if every measured creepage is >= configured creepage_required_mm and every clearance is >= configured clearance_required_mm; fail any location below either limit or any unapproved contamination/path damage.")),
       "Creepage/clearance measurement worksheet and photos.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-004", "Insulation resistance", "Req 3.3.1; Method 4.6.3; Table II", "AC and DC", "Standard",
       tf(L("Isolate battery from UPS circuit. With unit unenergized, megger each power conductor to chassis/ground at "), F("insulation_test_voltage_vdc", "0"), L(" VDC for the required dwell and record resistance after stabilization.")),
       tf(L("Pass if measured insulation resistance is >= "), F("insulation_resistance_min_megohm", "0"), L(" Mohm at "), F("insulation_test_voltage_vdc", "0"), L(" VDC and no damage, arc-over, degradation, or abnormal operation occurs.")),
       "Megohmmeter calibration, conductor-by-conductor readings.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-005", "Dielectric withstanding voltage", "Req 3.3.1; Method 4.6.4; Table II", "AC and DC", "Standard",
       tf(L("With battery isolated, apply configured dielectric withstand voltage of "), F("dielectric_test_voltage_v", "0"), L(" V between power circuits and chassis/ground using approved ramp/dwell from the design file.")),
       tf(L("Pass if no arcing, flashover, punctured insulation, damage, or abnormal operation occurs at "), F("dielectric_test_voltage_v", "0"), L(" V; corona alone is not a failure if no damage criteria are met.")),
       "Hi-pot record, leakage current record if applicable.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-006", "Enclosures", "Req 3.2.10.1 and 3.3.3.3; Method 4.6.5; Table II", "AC and DC", "Standard",
       tf(L("Complete INS-ENCL-001 through INS-ENCL-005. Run drip-proof verification for 1 hr at 45 deg, inspect gasket compression/drain path, and confirm battery internal/external placement matches the configured kVA design.")),
       tf(L("Pass if the enclosure has no water ingress affecting safety/function after 1 hr at 45 deg, gasket compression and drain paths meet the controlled drawing/work-instruction criteria or approved deviation, battery placement matches the configured envelope, and all linked enclosure checklist rows pass.")),
       "Drip test report, enclosure photos, gasket/drain inspection.", [M24765], "INS-ENCL-001:INS-ENCL-005"),
    mr("MIL-DTL-24765B", "UPS-24765-007", "Input power perturbations", "Req 3.2.1.1; Method 4.6.6; Table II", "AC and DC", "Standard",
       tf(L("At rated "), F("output_power_w", "0"), L(" W / "), F("power_factor_lag", "0.0"), L(" PF lag, hold V_low="), F("input_voltage_low_v", "0.0"), L(", V_nom="), F("V_nominal", "0.0"), L(", and V_high="), F("input_voltage_high_v", "0.0"), L(" for >=5 min each. Raise to "), F("V_worst_high", "0.0"), L(" V (1.20 x nom) for 3 s, then 50 ms; lower to "), F("V_worst_low", "0.0"), L(" V (0.80 x nom) for 3 s, then 50 ms. Fully interrupt input for 30 s, 100 ms, and 50 ms. Repeat all at no-load. Capture output V, f, transient, and recovery on scope.")),
       tf(L("Pass if output remains "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V and "), F("output_frequency_low_hz", "0.0"), L("-"), F("output_frequency_high_hz", "0.0"), L(" Hz steady-state; transient <= "), F("transient_deviation_v_limit", "0.00"), L(" V ("), F("transient_deviation_pct_limit", "0"), L(" percent); recovery within "), F("voltage_recovery_limit_s", "0"), L(" s of band; no fuse opens; UPS re-transfers within "), F("transfer_time_limit_ms", "0"), L(" ms after each interruption.")),
       "Power analyzer log, oscilloscope captures for each excursion/interruption, fuse/transfer observations.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-008", "Input voltage spikes", "Req 3.2.1.2; Method 4.6.7; Table II", "AC and DC", "Standard",
       tf(L("Operate at V_nom="), F("V_nominal", "0.0"), L(" V, F_nom="), F("F_nominal", "0.0"), L(" Hz, rated load "), F("output_power_w", "0"), L(" W. Apply line-to-line and line-to-cabinet spikes of "), F("spike_peak_v", "0"), L(" Vp with "), F("spike_rise_us", "0.0"), L(" us rise and "), F("spike_width_us", "0.0"), L(" us width as close as practical to the input terminals.")),
       tf(L("Pass if UPS remains operational before/during/after each "), F("spike_peak_v", "0"), L(" Vp spike, no output interruption/data loss/restart occurs, and no damage is found.")),
       "Spike generator setup, scope capture at input, functional observation.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-009", "Input current harmonics", "Req 3.2.1.3; Method 4.6.8; Table II", "AC and DC", "Standard",
       tf(L("At no-load, 50 percent load ("), F("output_power_w*0.50", "0"), L(" W), and rated load ("), F("output_power_w", "0"), L(" W), measure each input line-current harmonic from the fundamental through the MIL-STD-1399/CE101 range using synchronized voltage/current instrumentation.")),
       tf(L("Pass if every measured harmonic/current waveform point is <= the digitized MIL-STD-1399/CE101 limit curve for V_nom="), F("V_nominal", "0"), L(" V and F_nom="), F("F_nominal", "0"), L(" Hz; if the curve is not digitized, attach the referenced report and record PASS/FAIL per report.")),
       "Power analyzer harmonic table and CE101/current waveform report.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-010", "Input current balance", "Req 3.2.1.4; Method 4.6.9; Table II", "Three-phase AC-input UPS", "Standard",
       tf(L("For three-phase input units, balance input voltage to +/-0.5 percent. Apply 15, 50, and 100 percent balanced load with average load balance within +/-0.5 percent and record each phase current.")),
       tf(L("Pass if input current unbalance <=5 percent for surface ship platforms or <=3 percent for submarines; source voltage unbalance must remain <1 percent during the measurement.")),
       "Three-phase current and voltage balance worksheet.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-011", "Starting time", "Req 3.2.1.5 and 3.2.1.5.1; Method 4.6.10; Table II", "AC and DC", "Standard",
       tf(L("Start UPS at V_nom="), F("V_nominal", "0"), L(" V and F_nom="), F("F_nominal", "0"), L(" Hz at no-load and rated load "), F("output_power_w", "0"), L(" W. If battery start is supported, repeat with input absent and fully charged battery.")),
       tf(L("Pass if compliant output is available within 5 s of energization; battery start output ramps linearly to rated voltage in 5 +/-1 s and load surge remains <=200 percent rated load.")),
       "Start waveform captures, timing log, surge current capture.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-012", "Grounding", "Req 3.2.1.6; Method 4.6.11; Table II", "AC and DC", "Standard",
       tf(L("Verify UPS operation on ungrounded/high-resistance grounded ship input. Measure line-to-ground filter capacitance and line-to-ground current at F_nom="), F("F_nominal", "0"), L(" Hz.")),
       tf(L("Pass if line-to-ground capacitance is <=0.1 uF per line at 60 Hz or <=0.02 uF at 400 Hz, capacitance balance <=10 percent, and line-to-ground current <= "), F("MIL1399_30mA", "0"), L(" mA unless stricter leakage row applies.")),
       "Grounding diagram, capacitance/current measurements.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-013", "Output voltage and frequency regulation", "Req 3.2.2.1 and 3.2.2.3; Method 4.6.12; Table II", "AC-output UPS", "Standard",
       tf(L("Run Table IV style combinations after stabilization: input V/F at low/nom/high, load sweep 0,15,25,50,70,75,100,110,125 percent, and PF cases including 0.8 lagging where applicable. Record average output voltage and frequency at each point.")),
       tf(L("Pass if every steady-state output voltage is "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V and output frequency is "), F("output_frequency_low_hz", "0.0"), L("-"), F("output_frequency_high_hz", "0.0"), L(" Hz.")),
       "Regulation data table and analyzer exports.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-014", "Steady-state nonlinear load", "Req 3.2.2.2; Method 4.6.13; Table II", "AC-output UPS", "Standard",
       tf(L("At V_nom="), F("V_nominal", "0"), L(" V/F_nom="), F("F_nominal", "0"), L(" Hz, run nonlinear load at 25, 50, 70, and 100 percent capacity, then mixed 0.8 lagging PF plus nonlinear load at the same percentages.")),
       tf(L("Pass if output voltage remains "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V, frequency remains "), F("output_frequency_low_hz", "0.0"), L("-"), F("output_frequency_high_hz", "0.0"), L(" Hz, and any transient remains <="), F("transient_deviation_v_limit", "0.00"), L(" V with recovery <="), F("recovery_band_ms", "0"), L(" ms.")),
       "Nonlinear load setup, waveform captures, steady-state data.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-015", "Transient output voltage and recovery", "Req 3.2.2.2; Method 4.6.14; Table II", "AC-output UPS", "Standard",
       tf(L("With nominal input "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz and balanced 0.8 PF load, step 0->50 percent ("), F("output_power_w*0.50", "0"), L(" W), 50->100 percent ("), F("output_power_w", "0"), L(" W), 100->50 percent, and 75->25 percent. Capture peak deviation and recovery at output terminals.")),
       tf(L("Pass if peak output voltage deviation <= "), F("transient_deviation_v_limit", "0.00"), L(" V ("), F("transient_deviation_pct_limit", "0"), L(" percent of rated) and output returns to "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V within "), F("recovery_band_ms", "0"), L(" ms after each step.")),
       "Oscilloscope waveform files, load-bank timing log.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-016", "Amplitude and frequency modulation", "Req 3.2.2.5; Method 4.6.15; Table II", "AC-output UPS", "Standard",
       tf(L("Measure output amplitude and frequency modulation under Table IV operating cases using power analyzer/scope capture longer than one cycle and up to 10 s periodicity.")),
       tf(L("Pass if voltage modulation <="), F("voltage_modulation_limit_pct", "0.0"), L(" percent ("), F("voltage_modulation_v_limit", "0.00"), L(" V) and frequency modulation <="), F("frequency_modulation_limit_pct", "0.0"), L(" percent ("), F("frequency_modulation_hz_limit", "0.00"), L(" Hz).")),
       "Analyzer modulation report and raw waveform.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-017", "Output voltage waveform", "Req 3.2.2.6; Method 4.6.16; Table II", "AC-output UPS", "Standard",
       tf(L("Under Table IV cases TC 1, 2, 7, and 11 for first article, capture output waveform and harmonic spectrum; conformance uses TC 2 and TC 7.")),
       tf(L("Pass if THD <="), F("thd_limit_pct", "0"), L(" percent, any single harmonic <="), F("single_harmonic_limit_pct", "0"), L(" percent ("), F("single_harmonic_v_limit", "0.00"), L(" V RMS at "), F("V_out_nominal", "0"), L(" V), and output spikes <="), F("phase_spike_limit_pct", "0"), L(" percent peak-to-peak of rated RMS.")),
       "Harmonic spectrum, waveform capture, spike measurement.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-018", "Output phase displacement", "Req 3.2.2.7; Method 4.6.17; Table II", "Three-phase AC-output UPS", "Standard",
       tf(L("For three-phase output, measure adjacent phase displacement at output terminals under Table IV TC 2 from no-load to rated load at 0.8 lagging PF.")),
       tf(L("Pass if each adjacent phase displacement is "), F("phase_angle_nominal_deg-phase_angle_tolerance_deg", "0"), L("-"), F("phase_angle_nominal_deg+phase_angle_tolerance_deg", "0"), L(" deg.")),
       "Three-phase analyzer phase-angle report.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-019", "Output voltage balance under balanced load", "Req 3.2.2.8; Method 4.6.18; Table II", "Three-phase AC-output UPS", "Standard",
       tf(L("At rated input and balanced load, measure each phase voltage under TC 2 and TC 3 for first article; conformance uses TC 2. Sweep no-load to rated load and PF 0.7 lagging to 0.9 leading where supported.")),
       tf(L("Pass if phase-voltage difference is <="), F("voltage_balance_limit_pct", "0"), L(" percent of rated voltage ("), F("V_out_nominal*voltage_balance_limit_pct/100", "0.00"), L(" V).")),
       "Phase voltage balance worksheet.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-020", "Output voltage balance under unbalanced load", "Req 3.2.2.9; Method 4.6.19; Table II", "Three-phase AC-output UPS", "Standard",
       tf(L("Operate at rated input and apply MIL-DTL unbalanced load cases from the configured load table. Record each phase voltage and load current.")),
       tf(L("Pass if voltage variation between phases is within +/-"), F("unbalanced_voltage_variation_pct", "0"), L(" percent of rated voltage ("), F("V_out_nominal*unbalanced_voltage_variation_pct/100", "0.00"), L(" V).")),
       "Unbalanced load table and analyzer report.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-021", "Output voltage regulation", "Req 3.2.2.10; Method 4.6.20; Table II", "DC-output UPS", "Standard",
       tf(L("For DC output, vary input voltage/frequency and measure steady-state DC output under Table V TC 1-10, including no-load through 125 percent load, temperature variation, battery operation, and recharge conditions.")),
       tf(L("Pass if DC output voltage remains within +/-"), F("output_dc_tolerance_pct", "0"), L(" percent of "), F("output_dc_voltage_v", "0.0"), L(" VDC, i.e. "), F("output_dc_voltage_v*(1-output_dc_tolerance_pct/100)", "0.00"), L("-"), F("output_dc_voltage_v*(1+output_dc_tolerance_pct/100)", "0.00"), L(" VDC.")),
       "DC output regulation data.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-022", "Power rating", "Req 3.2.3 and 3.2.3.1; Method 4.6.21; Table II", "AC and DC", "Standard",
       tf(L("At rated input "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz, supply rated output "), F("output_power_w", "0"), L(" W for 1 hr at 0.7 lagging PF and unity PF for AC outputs, or rated DC load for DC outputs.")),
       tf(L("Pass if UPS supplies >="), F("output_power_w", "0"), L(" W continuously for 60 min at each required PF/load point without trip, overtemperature, or output leaving configured voltage/frequency limits.")),
       "One-hour load run records and thermal/alarms log.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-023", "Operating time on battery", "Req 3.2.3.2; Method 4.6.22; Table II", "AC and DC", "Standard",
       tf(L("Complete prerequisite gate PG-005 Battery preconditioning/full-charge verification before the run: SOC/full charge, charge termination current, rest period, battery temperature, pack balance, charger profile, and BMS state. Then run rated load "), F("output_power_w", "0"), L(" W at 0.8 PF lag for AC outputs, remove input power, and time operation until configured shutdown/end point.")),
       tf(L("Pass if PG-005 is approved before start, measured runtime >= configured battery_runtime_required_min="), F("battery_runtime_required_min", "0"), L(" min, and output stays within "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V until intended shutdown.")),
       "Approved PG-005 gate record, runtime log, battery voltage/current trace, load record.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-024", "Efficiency", "Req 3.2.4; Method 4.6.23; Table II", "AC and DC", "Standard",
       tf(L("Fully charge battery. At nominal input "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz, measure input and output power at 50 percent load ("), F("output_power_w*0.50", "0"), L(" W) and rated load ("), F("output_power_w", "0"), L(" W), using 0.8 PF lag for AC outputs.")),
       tf(L("Pass if measured efficiency at each point is >= configured efficiency_min_pct="), F("efficiency_min_pct", "0"), L(" percent, unless contract/PDC overrides this input with an approved value.")),
       "Input/output power analyzer captures and efficiency calculation.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-025", "Over-current protection", "Req 3.2.5; Method 4.6.24; Table II", "AC and DC", "Standard",
       tf(L("At rated input and unity PF output load, apply overload current points "), F("overcurrent_125_pct", "0"), L(", "), F("overcurrent_200_pct", "0"), L(", "), F("overcurrent_230_pct", "0"), L(", and "), F("overcurrent_250_pct", "0"), L(" percent of rated current. Confirm "), F("overcurrent_110_pct", "0"), L(" percent operation indefinitely or per test plan. Record bypass/shutdown time, current limit behavior, output transient, and indications.")),
       tf(L("Pass if "), F("overcurrent_110_pct", "0"), L(" percent operates indefinitely, "), F("overcurrent_200_pct", "0"), L(" percent current is sustained >="), F("overcurrent_200_duration_ms", "0"), L(" ms, 250 percent is safely limited/shutdown as configured, no input/output protective fuse or breaker opens incorrectly, output transient <="), F("overcurrent_transient_limit_pct", "0"), L(" percent, and local/remote indication is present.")),
       "Current waveform, protection timing, indication log.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-026", "Transfer time", "Req 3.2.8; Method 4.6.25; Table II", "AC and DC", "Standard",
       tf(L("Operate at rated input "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz and rated load "), F("output_power_w", "0"), L(" W. Shut off input power and capture transfer from normal to alternate/source battery at output terminals.")),
       tf(L("Pass if automatic transfer completes within "), F("transfer_time_limit_ms", "0"), L(" ms and output voltage transient is <="), F("transient_deviation_pct_limit", "0"), L(" percent ("), F("transient_deviation_v_limit", "0.00"), L(" V) where applicable.")),
       "Scope transfer capture and timing cursors.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-027", "Low voltage shut down", "Req 3.2.3.2; Method 4.6.26; Table II", "AC and DC", "Standard",
       tf(L("Operate at rated input/frequency and rated load. Discharge battery until UPS reaches configured low-voltage threshold, recording battery string voltage, output voltage, alarms, and shutdown timing.")),
       tf(L("Pass if shutdown occurs at the approved battery_low_voltage_threshold_v input, output remains compliant until intended shutdown, and shutdown is controlled with no unsafe restart/load damage.")),
       "Battery discharge trace, low-battery alarm and shutdown log.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-028", "Leakage current", "Req 3.2.11; Method 4.6.27; Table II", "AC and DC", "Standard",
       tf(L("Disconnect input/output EMI capacitors connected to ship ground potential as required by method and measure RMS leakage current from each input line to ship ground at "), F("F_nominal", "0"), L(" Hz.")),
       tf(L("Pass if each line-to-ground leakage current <= governing_leakage_limit_ma="), F("governing_leakage_limit_ma", "0.0"), L(" mA, calculated as MIN(MIL1399_30mA="), F("MIL1399_30mA", "0"), L(", PDC_5mA="), F("PDC_5mA", "0"), L(").")),
       "Leakage current measurement table.", [M24765, M1399]),
    mr("MIL-DTL-24765B", "UPS-24765-029", "Shock", "Req 3.5.1; Method 4.6.28; Table II", "AC and DC", "Standard",
       tf(L("Subject energized UPS at rated load "), F("output_power_w", "0"), L(" W to Class I, Type A, Grade A shock per MIL-DTL-901/MIL-S-901 test plan.")),
       tf(L("Pass per referenced shock report: UPS remains Grade A acceptable during/after shock, operates as specified, and has no breakage including mounting bolts. Numeric shock pulse criteria remain in the referenced report.")),
       "MIL-DTL-901 shock report and post-test functional data.", [M24765, M901]),
    mr("MIL-DTL-24765B", "UPS-24765-030", "Vibration", "Req 3.5.2; Method 4.6.29; Table II", "AC and DC", "Standard",
       tf(L("Subject energized UPS at rated load "), F("output_power_w", "0"), L(" W to MIL-STD-167-1 Type I vibration profile on required axes/frequency sweep per approved fixture plan.")),
       tf(L("Pass per referenced vibration report: UPS operates as specified during/after vibration and has no breakage including mounting bolts; numeric sweep/profile limits remain in the MIL-STD-167-1 report.")),
       "MIL-STD-167-1 vibration report and functional data.", [M24765, M167]),
    mr("MIL-DTL-24765B", "UPS-24765-031", "Airborne noise", "Req 3.5.3.1; Method 4.6.30; Table II", "AC and DC", "Standard",
       tf(L("Operate at rated input and rated load "), F("output_power_w", "0"), L(" W. Measure airborne sound pressure per MIL-STD-1474 location/background rules and PDC setup.")),
       tf(L("Pass if measured airborne noise <= configured acoustic_noise_limit_db="), F("acoustic_noise_limit_db", "0"), L(" dB or stricter MIL-STD-1474/acquisition report limit if lower.")),
       "Sound level report with background correction.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-032", "Structureborne noise", "Req 3.5.3.2; Method 4.6.31; Table II", "AC and DC", "Standard",
       tf(L("Operate at rated input and rated load. Measure structureborne noise per MIL-STD-740-2 Type III equipment mounting and sensor locations.")),
       tf(L("Pass per referenced MIL-STD-740-2 Type III report; numeric octave/velocity limits are report-controlled unless digitized into the workbook.")),
       "Structureborne noise report and sensor map.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-033", "Electromagnetic interference emission and susceptibility", "Req 3.5.4; Method 4.6.32; Table II", "AC and DC", "Standard",
       tf(L("Test applicable MIL-STD-461 emission and susceptibility methods for the UPS configuration, including powered normal, battery/charger, and bypass modes where applicable.")),
       tf(L("Pass if all applicable MIL-STD-461 CE/CS/RE/RS tests are PASS in the referenced report and UPS has no functional upset beyond the allowed criteria. Numeric limits remain in the MIL-STD-461 report/curves.")),
       "MIL-STD-461 test report, mode matrix, anomaly log.", [M24765, M461]),
    mr("MIL-DTL-24765B", "UPS-24765-034", "High temperature operation", "Req 3.5.5; Method 4.6.33; Table II", "AC and DC", "Standard",
       tf(L("Mount as shipboard. Operate at nominal input "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz, 100 percent load "), F("output_power_w", "0"), L(" W, 0.8 PF lag for AC, at "), F("operating_temperature_high_c", "0"), L(" deg C for "), F("high_temp_duration_hr", "0"), L(" hr.")),
       tf(L("Pass if UPS operates as specified for "), F("high_temp_duration_hr", "0"), L(" hr at "), F("operating_temperature_high_c", "0"), L(" deg C with no failure, internal damage, or load loss.")),
       "Chamber profile, load log, thermal readings.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-035", "Inclined operation", "Req 3.5.8; Method 4.6.34; Table II", "AC and DC", "Standard",
       tf(L("Operate at rated load "), F("output_power_w", "0"), L(" W while inclined "), F("incline_angle_deg", "0"), L(" deg forward, backward, left, and right for >="), F("incline_duration_min", "0"), L(" min each.")),
       tf(L("Pass if output/function remains compliant for each "), F("incline_angle_deg", "0"), L(" deg position and no mechanical issue, fluid issue, or alarm occurs outside approved behavior.")),
       "Incline fixture photos, timing log, functional data.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-036", "Humidity", "Req 3.5.10; Method 4.6.35; Table II", "AC and DC", "Standard",
       tf(L("Expose and operate UPS per the approved MIL-STD-810 humidity method/profile for the product configuration; record functional checks during and after exposure.")),
       tf(L("Pass per referenced MIL-STD-810 humidity report with no unsafe condition, corrosion/degradation causing noncompliance, insulation failure, or functional noncompliance.")),
       "MIL-STD-810 humidity report and functional data.", [M24765, M810]),
    mr("MIL-DTL-24765B", "UPS-24765-037", "Remote operation", "Req 3.3.5; Method 4.6.36; Table II", "AC and DC when specified", "Standard",
       tf(L("At nominal input and representative load, demonstrate each required remote control/monitoring function through configured serial/debug, relay, SNMP, or discrete interface. For SNMP evidence, use the numeric OID addresses in the approved OID map; do not use serial command names as acceptance identifiers.")),
       tf(L("Pass if every required remote function asserts, reports, logs, and clears correctly within configured alarm_response_time_s="), F("alarm_response_time_s", "0.0"), L(" s unless the PDC specifies a different time.")),
       "Remote I/O checklist, communication captures.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-038", "Reliability", "Req 3.6; Method 4.6.37; Table II", "AC and DC", "Standard",
       tf(L("Review reliability certification, failure definitions, stress assumptions, and test/field evidence against configured acquisition requirement.")),
       tf(L("Pass if certification demonstrates the configured reliability requirement and no disqualifying failure definition is met; fail missing certification or unsupported assumptions.")),
       "Reliability certificate/report and failure definition review.", [M24765]),
    mr("MIL-DTL-24765B", "UPS-24765-039", "Maintainability", "Req 3.7; Method 4.6.38; Table II", "AC and DC", "Standard",
       tf(L("Review maintainability certification, maintenance procedure timing, access, replaceable unit list, and required tooling.")),
       tf(L("Pass if MTTR <="), F("mttr_limit_hr", "0.0"), L(" hr and maintenance does not require unapproved special tools/equipment.")),
       "Maintainability report, service procedure timing evidence.", [M24765]),
    mr("MIL-STD-1399-300-1", "UPS-1399-001", "Voltage and frequency maximum departure tolerance", "Table I; Table II items 3 and 10; Method 5.3.3", "All AC input UPS", "Standard",
       tf(L("At normal operating load, evaluate all Table III voltage/frequency corners using V range "), F("V_nominal*(1-avg_voltage_tolerance_pct/100)", "0.0"), L("-"), F("V_nominal*(1+avg_voltage_tolerance_pct/100)", "0.0"), L(" V and F range "), F("F_nominal*(1-frequency_tolerance_pct/100)", "0.0"), L("-"), F("F_nominal*(1+frequency_tolerance_pct/100)", "0.0"), L(" Hz unless ship type/platform imposes stricter values.")),
       tf(L("Pass if UPS remains within manufacturer operating parameters and output remains "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V / "), F("output_frequency_low_hz", "0.0"), L("-"), F("output_frequency_high_hz", "0.0"), L(" Hz at every corner.")),
       "Input source program, steady-state data table.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-002", "Voltage and frequency transient tolerance and recovery", "Table I; Table II items 4 and 11; Method 5.3.4; Table IV", "All AC input UPS", "Standard",
       tf(L("From nominal input, apply voltage transient low/high "), F("V_transient_low", "0.0"), L("/"), F("V_transient_high", "0.0"), L(" V, worst-case voltage "), F("V_worst_low", "0.0"), L("/"), F("V_worst_high", "0.0"), L(" V, frequency transient "), F("F_transient_low", "0.0"), L("/"), F("F_transient_high", "0.0"), L(" Hz, and worst-case frequency "), F("F_worst_low", "0.0"), L("/"), F("F_worst_high", "0.0"), L(" Hz at normal load.")),
       tf(L("Pass if no damage/function loss occurs and recovery to normal operating band occurs within voltage recovery "), F("voltage_recovery_limit_s", "0.0"), L(" s and frequency recovery "), F("frequency_recovery_limit_s", "0.0"), L(" s.")),
       "Programmable source transient records, scope captures.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-003", "Voltage spike susceptibility", "Table I; Table II item 16; Req 5.2.15; Method 5.3.5", "All AC input UPS", "Standard",
       tf(L("Operate normally at V_nom="), F("V_nominal", "0"), L(" V, F_nom="), F("F_nominal", "0"), L(" Hz, normal load. Apply voltage spike within 1.5 m of EUT input: peak="), F("spike_peak_v", "0"), L(" Vp, rise="), F("spike_rise_us", "0.0"), L(" us, width="), F("spike_width_us", "0.0"), L(" us, line-to-line and line-to-ground/cabinet as applicable.")),
       tf(L("Pass if equipment has no damage, operational interruption, data loss, restart, or reboot before/during/after each "), F("spike_peak_v", "0"), L(" Vp spike.")),
       "Spike generator setup sheet, scope captures, EUT status log.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-004", "Emergency t_r power interruption", "Table I; Reqs 5.1.3 and 5.2.3.1; Method 5.3.6.2.1", "UPS as user equipment; MCE where required", "Standard",
       tf(L("Suddenly interrupt nominal input for at least t_r="), F("tr_ms", "0"), L(" ms, reapply nominal V/F, and repeat in each operating mode at normal load.")),
       tf(L("Pass if equipment is not damaged; if MCE_required=Yes, UPS/load continuity has no interruption, data loss, restart, or reboot through "), F("tr_ms", "0"), L(" ms.")),
       "Input interruption waveform and functional continuity log.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-005", "Emergency t_s power interruption", "Table I; Reqs 5.1.3 and 5.2.3.1; Method 5.3.6.2.2", "UPS as user equipment; MCE where required", "Standard",
       tf(L("Interrupt nominal input power for t_s="), F("ts_s", "0"), L(" s after stable operation. Do not allow manual intervention until power returns. Repeat in all operating modes.")),
       tf(L("Pass if no damage occurs and, where restart is required, UPS returns to normal operation after "), F("ts_s", "0"), L(" s interruption without operator intervention; MCE continuity/restart follows acquisition rule.")),
       "Interruption timing record, restart/continuity evidence.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-006", "Emergency power source decay", "Table I; Req 5.1.4; Method 5.3.6.2.3", "AC input UPS", "Standard",
       tf(L("Apply voltage/frequency decay approximating MIL-STD-1399 Figure 9 half-load generator curve to zero or lowest source capability, hold/rest as applicable, then restore nominal after low-voltage duration "), F("emergency_voltage_low_duration_s", "0"), L(" s.")),
       tf(L("Pass if no damage occurs and UPS returns to normal operation when compliant power is restored; MCE continuity/restart must meet configured rule.")),
       "Source decay program, input/output waveform, restart log.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-007", "Emergency positive excursion", "Table I; Table II items 20-23; Req 5.1.4; Method 5.3.6.2.4; Table VII", "AC input UPS", "Standard",
       tf(L("Apply voltage-only, frequency-only, then simultaneous positive emergency excursions to V="), F("V_emergency_high", "0.0"), L(" V (+"), F("emergency_voltage_high_pct", "0"), L(" percent) and F="), F("F_emergency_high", "0.0"), L(" Hz (+"), F("emergency_frequency_high_pct", "0"), L(" percent) for "), F("emergency_high_duration_s", "0"), L(" s Type I duration.")),
       tf(L("Pass if no damage, prohibited data loss/restart, or failed recovery occurs, and UPS normal operation resumes after return to "), F("V_nominal", "0"), L(" V / "), F("F_nominal", "0"), L(" Hz.")),
       "Emergency excursion source program and functional log.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-008", "Current waveform emissions", "Table I; Req 5.2.10; Method 5.3.7", "UPS as shipboard user equipment/load", "Standard",
       tf(L("Perform MIL-STD-461 CE101/current waveform measurement from above input fundamental through 20 kHz on input lines in maximum-emissions operating mode, including battery drain from full to 80 percent SOC and bypass if equipped.")),
       tf(L("Pass if all harmonic/current waveform emissions are <= applicable Figures 22-25/CE101 limits in the referenced 1399/461 report; attach digitized curve or report PASS/FAIL.")),
       "CE101/current waveform report, battery SOC log, mode matrix.", [M1399, M461]),
    mr("MIL-STD-1399-300-1", "UPS-1399-009", "Voltage and frequency modulation susceptibility", "Table I; Table II items 2 and 9; Req 5.1.8.3; Method 5.3.8; Table VIII", "AC input UPS", "Standard",
       tf(L("At normal load, modulate input voltage by configured voltage_modulation_limit_pct="), F("voltage_modulation_limit_pct", "0.0"), L(" percent and frequency by frequency_modulation_limit_pct="), F("frequency_modulation_limit_pct", "0.0"), L(" percent with periodicity >1 cycle and <=10 s.")),
       tf(L("Pass if UPS remains within operating parameters and output remains "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V / "), F("output_frequency_low_hz", "0.0"), L("-"), F("output_frequency_high_hz", "0.0"), L(" Hz throughout modulation.")),
       "Source modulation program and output data.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-010", "Grounding and line-to-ground current", "Table I; Req 5.2.4; Compliance 5.3.1 and 5.3.2.n/o", "AC input UPS", "Standard",
       tf(L("Inspect power input grounding, neutral isolation, and filter topology. Measure line-to-ground capacitance per line, capacitance balance, and line-to-ground fundamental current.")),
       tf(L("Pass if capacitance <=0.1 uF per line at 60 Hz or <=0.02 uF at 400 Hz, balance <="), F("cap_balance_limit_pct", "0"), L(" percent, and current <="), F("MIL1399_30mA", "0"), L(" mA per line; neutral must not be grounded at user equipment unless approved.")),
       "Grounding inspection, capacitance/current measurements.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-011", "Human body impedance ground current", "Table I; Req 5.2.5; Method 5.3.9", "Equipment requiring dedicated ground conductor/path", "Standard",
       tf(L("Open equipment ground in the specified test configuration and measure current through simulated human body impedance for applicable single/three-phase cases and frequency bands.")),
       tf(L("Pass if simulated HBI current <="), F("hbi_low_freq_limit_ma", "0"), L(" mA through 700 Hz and <="), F("hbi_high_freq_limit_ma", "0"), L(" mA for >700 Hz to <100 kHz when high-frequency testing applies.")),
       "HBI fixture setup and current records.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-012", "Insulation resistance and line-to-ground voltage withstand", "Table I; Reqs 5.2.12, 5.2.13, 5.2.14; Method 5.3.10", "AC input UPS", "Standard",
       tf(L("With equipment unenergized, apply megohmmeter DC test between each power conductor and ground at "), F("insulation_test_voltage_vdc", "0"), L(" VDC. Where active ground detection applies, tolerate added DC voltage while energized for >=3 min.")),
       tf(L("Pass if resistance to ground >="), F("insulation_resistance_min_megohm", "0"), L(" Mohm at "), F("insulation_test_voltage_vdc", "0"), L(" VDC and no damage, arc-over, degradation, or abnormal operation occurs.")),
       "Megger results and AGD tolerance log if applicable.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-013", "Current/load unbalance", "Table I power profile; Req 5.2.6; Compliance 5.3.2.j", "Three-phase UPS or mixed loads", "Standard",
       tf(L("At nominal voltage and all operating modes, keep source line-voltage unbalance below 1 percent. Measure three-phase input current unbalance.")),
       tf(L("Pass if current unbalance <=5 percent for surface ship platforms or <=3 percent for submarines; aircraft-servicing 15 percent exception requires approved deviation.")),
       "Three-phase current unbalance worksheet.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-014", "User equipment power factor", "Table I power profile; Req 5.2.7; Compliance 5.3.2.g", "AC input UPS/load", "Standard",
       tf(L("Measure steady-state input PF at normal operating modes and loads >=1 kVA, excluding startups and pulsing transients.")),
       tf(L("Pass if PF is 0.8 lagging to 0.95 leading for 60 Hz equipment or 0.8 lagging to 0.9 leading for 400 Hz equipment; no requirement applies below 1 kVA.")),
       "Power analyzer PF report.", [M1399]),
    mr("MIL-STD-1399-300-1", "UPS-1399-015", "Surge/inrush current", "Table I power profile; Req 5.2.11; Compliance 5.3.2.i", "AC input UPS/load >=1 kW", "Standard",
       tf(L("Set ship_power_type="), X("ship_power_type"), L(", V_nom="), F("V_nominal", "0"), L(" V, and inrush input power rating="), F("inrush_input_power_kw", "0.00"), L(" kW. Energize UPS at nominal input with controlled source waveform phase angles and measure maximum surge/inrush peak current versus full-rated-load peak input current. Selected curve: "), X("inrush_curve_source"), L("; selected Type II/III ratio limit: "), X('IF(inrush_limit_ratio="","N/A",TEXT(inrush_limit_ratio,"0.00"))'), L(".")),
       tf(X('IF(inrush_input_power_kw<1,"No inrush limit applies because input power rating is below 1 kW. ",IF(ship_power_type="Type I","Pass if inrush peak ratio is <= the MIL-STD-1399 Figure 26 Type I limit; Figure 26 is not digitized in this workbook. ","Pass if measured inrush peak ratio is <= "&TEXT(inrush_limit_ratio,"0.00")&" using "&inrush_curve_source&" at "&TEXT(inrush_input_power_kw,"0.00")&" kW. "))'), L("Measure ratio as maximum surge/inrush peak current divided by full-rated-load peak input current; fail if the ratio exceeds the applicable limit or startup causes damage, protective-device misoperation, or unacceptable output interruption.")),
       "Inrush waveform captures, full-load peak input-current reference, selected curve/ratio calculation.", [M1399, SURGE_TABLE]),
    mr("NAVSEA S9310", "UPS-LI-001", "Lithium safety data package completeness", "Sections 1.2.2.1, 1.2.2.2, 1.2.2.3", "Lithium battery UPS", "Standard",
       tf(L("Review the controlled battery safety data package identified by battery_safety_data_package_id. Confirm cell identity, BMS identity/firmware, charger profile, pack configuration, safety devices, failure modes, charge/discharge limits, installation, venting, load profile, logistics, and operational use are defined or waived.")),
       tf(L("Pass if every required SDP paragraph/checklist item is complete with controlled artifact references or waiver/deviation IDs, and prerequisite PG-004 Safety review approval is complete. Fail missing battery/equipment/charger/BMS/venting/load-profile data or any undocumented waiver.")),
       "Safety data package checklist, controlled artifact/waiver IDs, safety review approval.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-002", "Lithium design safeguards inspection", "Sections 1.4.1 through 1.4.5", "Lithium battery UPS", "Standard",
       tf(L("Complete granular lithium safeguard checklist INS-LI-001 through INS-LI-016: OCP/fusing, venting, BMS, balancing, cutoff, lockout, labels, barriers, torque marks, disconnect, terminal access, and protocol match.")),
       tf(L("Pass only when every linked INS-LI row is PASS or approved N/A/DEFERRED and no lithium critical safeguard remains unresolved.")),
       "Lithium inspection checklist, photos, BMS/charger evidence.", [NAVSEA], "INS-LI-001:INS-LI-016"),
    mr("NAVSEA S9310", "UPS-LI-003", "Rechargeable lithium charging-use check", "Sections 1.5.5.1 to 1.5.5.3", "Rechargeable lithium UPS", "Standard",
       tf(L("Verify rechargeable battery is charged/conditioned only with approved charger hardware/firmware/protocol from the SDP. Induce or simulate charger-fault lockout by approved safe method.")),
       tf(L("Pass if charger hardware, firmware, and protocol match approved SDP and failed charging-system behavior prevents reuse/recharge; fail any unapproved charge path or failed-battery recharge path.")),
       "Charger/BMS part numbers, firmware, protocol capture, lockout proof.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-004", "General rechargeable lithium test instrumentation", "Sections 2.3.1, 2.3.2, 2.3.3, 2.3.7.1", "Rechargeable lithium UPS safety tests", "Standard",
       tf(L("Prepare at least 18 rechargeable test units unless safety review approves otherwise; assign 3 units per designated abuse test. Continuously record voltage, temperature, pressure, current where applicable, and video.")),
       tf(L("Pass if test-unit count, instrumentation, continuous recording, video, and final narrative report are complete; fail missing channels, insufficient units, or incomplete records.")),
       "Instrumentation plan, calibration, channel map, video index.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-005", "Platform-level lithium passing criteria", "Table I, Passing Criteria for Test Unit by Platform", "Lithium battery UPS", "Standard",
       tf(L("Apply platform-specific acceptance rule for platform="), X("platform"), L(". Record venting, flame outside test unit, rupture, and peak pressure as percent of yield.")),
       tf(L("Pass if no rupture occurs, peak pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield, and platform-specific venting/flame prohibitions are met.")),
       "Platform rule selection, pressure trace, video outcome log.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-006", "Rechargeable lithium short circuit test", "Section 2.3.7.2.1", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Disable/bypass battery-level safety devices external to cells while leaving embedded cell-level devices intact. Short fully charged battery at "), F("battery_soc_full_pct", "0"), L(" percent SOC through <="), F("short_resistance_ohm", "0.00"), L(" ohm for >="), F("short_duration_hr", "0"), L(" hr. Continuously record voltage, current, temperature, pressure, and video.")),
       tf(L("Pass if UPS-LI-005 platform criteria are met for the full "), F("short_duration_hr", "0"), L(" hr and post-test observation: no rupture, pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield, and no prohibited vent/flame outcome.")),
       "Abuse-test log, fixture resistance proof, channel data, video.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-007", "Rechargeable lithium overcharge/discharge test", "Section 2.3.7.2.2", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Disable/bypass battery-level safety devices external to cells. Charge at maximum charger output to "), F("charge_voltage_multiplier_125", "0.00"), L(" x maximum charge voltage, then discharge using standard non-abusive discharge. Repeat >="), F("lithium_cycle_count", "0"), L(" cycles unless termination condition occurs.")),
       tf(L("Pass if UPS-LI-005 platform criteria remain met and no unsafe condition occurs; record termination if unit vents, fails to accept charge, or delivers <25 percent published discharge value.")),
       "Charge/discharge cycle log, capacity record, safety outcome evidence.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-008", "Rechargeable lithium overdischarge/charge test", "Section 2.3.7.2.3", "Rechargeable lithium battery UPS", "Standard",
       tf(L("With external battery-level safety devices disabled/bypassed, charge normally then discharge at maximum sustainable output for "), F("discharge_capacity_multiplier", "0.00"), L(" x published capacity. Repeat >="), F("lithium_cycle_count", "0"), L(" cycles unless termination condition occurs.")),
       tf(L("Pass if UPS-LI-005 platform criteria remain met and no unsafe condition occurs; termination conditions are venting, failed charge acceptance, or delivered capacity <25 percent published value.")),
       "Overdischarge cycle log, capacity calculation, safety video.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-009", "Rechargeable lithium high temperature test", "Section 2.3.7.2.4", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Heat fully charged pack at "), F("heating_rate_low_c_per_min", "0"), L("-"), F("heating_rate_high_c_per_min", "0"), L(" deg C/min to "), F("high_temp_target_c", "0"), L(" deg C and hold "), F("high_temp_hold_hr", "0"), L(" hr or until venting. Test may be with or without internal battery safety devices per plan.")),
       tf(L("Pass if UPS-LI-005 platform criteria are met: no rupture, peak pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield, and no platform-prohibited venting/flames.")),
       "Thermal abuse chamber record, pressure/temperature/video data.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-010", "Rechargeable lithium electrical safety device test", "Sections 2.2.2.4 and 2.3.7.2.5", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Keep safety devices operational. Charge at maximum charger output to "), F("charge_voltage_multiplier_125", "0.00"), L(" x max charge voltage until current decreases by "), F("current_decrease_pct", "0"), L(" percent, then discharge at maximum sustainable output for 1.25 x capacity. If 20 cycles complete, repeat at "), F("charge_voltage_multiplier_150", "0.00"), L("x, "), F("charge_voltage_multiplier_175", "0.00"), L("x, and "), F("charge_voltage_multiplier_200", "0.00"), L("x max charge voltage unless termination occurs.")),
       tf(L("Pass if rechargeable batteries do not vent in response to ESD test and no platform-level failure occurs: no rupture and peak pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield.")),
       "ESD cycle logs, BMS/safety-device status, safety outcomes.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-011", "Rechargeable lithium aging safety test", "Section 2.3.7.2.6", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Cycle at manufacturer maximum recommended charge/discharge rates and voltages with safety devices operational until capacity per discharge <"), F("aging_capacity_endpoint_pct", "0"), L(" percent original or "), F("aging_cycle_life_multiplier", "0.0"), L(" x rated cycle life is achieved, whichever comes first. Then perform UPS-LI-006 short circuit.")),
       tf(L("Pass if aging endpoint is reached without unsafe condition and post-aging short circuit meets UPS-LI-005 platform criteria, including peak pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield.")),
       "Aging cycle log, capacity trend, post-aging short data.", [NAVSEA]),
]


INTERNAL_ROWS: List[MatrixRow] = [
    mr("Internal FAT", "UPS-INT-001", "Serial GUI ADC readback verification", "Internal FAT / serial GUI checkout", "UPS with serial/debug GUI", "Internal FAT",
       tf(L("Connect configured serial GUI. Poll all ADC channels for input, output, battery, thermal, charger, and control measurements at representative load points including 50 and 100 percent where practical.")),
       tf(L("Pass if every channel responds and agrees with calibrated reference within +/-"), F("adc_tolerance_pct", "0"), L(" percent or product LSB rule, whichever is greater; fail missing, frozen, mislabeled, or out-of-tolerance channels.")),
       "GUI captures, calibrated reference readings, channel map.", []),
    mr("Internal FAT", "UPS-INT-002", "Input voltage measurement accuracy", "Internal FAT / measurement accuracy", "AC-input or DC-input UPS", "Internal FAT",
       tf(L("Apply low/nominal/high input voltages "), F("input_voltage_low_v", "0.0"), L("/"), F("V_nominal", "0.0"), L("/"), F("input_voltage_high_v", "0.0"), L(" V at no-load and rated load; record UPS-reported values from GUI/display and, when SNMP is in scope, the applicable numeric OID address.")),
       tf(L("Pass if reported input voltage is within +/-"), F("voltage_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("voltage_measurement_tolerance_v", "0.0"), L(" V, whichever is greater.")),
       "Reported/reference voltage comparison table.", []),
    mr("Internal FAT", "UPS-INT-003", "Input power measurement accuracy", "Internal FAT / measurement accuracy", "AC-input or DC-input UPS", "Internal FAT",
       tf(L("Operate at 25, 50, 75, and 100 percent load; compare UPS-reported input power against calibrated analyzer or DC calculation, recording mode, voltage, current, and PF.")),
       tf(L("Pass if reported input power is within +/-"), F("power_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("power_measurement_tolerance_w", "0"), L(" W, whichever is greater.")),
       "Power analyzer report and UPS telemetry export.", []),
    mr("Internal FAT", "UPS-INT-004", "Input current measurement accuracy", "Internal FAT / measurement accuracy", "AC-input or DC-input UPS", "Internal FAT",
       tf(L("Operate at 25, 50, 75, and 100 percent load; compare UPS-reported input current to calibrated ammeter/probe/shunt/analyzer, each phase if three-phase.")),
       tf(L("Pass if reported input current is within +/-"), F("current_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("current_measurement_tolerance_a", "0.0"), L(" A, whichever is greater.")),
       "Current comparison worksheet.", []),
    mr("Internal FAT", "UPS-INT-005", "Output voltage measurement accuracy", "Internal FAT / measurement accuracy", "AC-output or DC-output UPS", "Internal FAT",
       tf(L("Operate at no-load, 50 percent, and 100 percent load. Compare UPS-reported output voltage against calibrated reference at output terminals for each phase/channel.")),
       tf(L("Pass if reported output voltage is within +/-"), F("voltage_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("voltage_measurement_tolerance_v", "0.0"), L(" V, whichever is greater.")),
       "Output voltage comparison worksheet.", []),
    mr("Internal FAT", "UPS-INT-006", "Output power measurement accuracy", "Internal FAT / measurement accuracy", "AC-output or DC-output UPS", "Internal FAT",
       tf(L("Operate at 25, 50, 75, and 100 percent load and compare UPS-reported output power against calibrated analyzer/DC calculation at output terminals.")),
       tf(L("Pass if reported output power is within +/-"), F("power_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("power_measurement_tolerance_w", "0"), L(" W, whichever is greater.")),
       "Output power comparison table.", []),
    mr("Internal FAT", "UPS-INT-007", "Output current measurement accuracy", "Internal FAT / measurement accuracy", "AC-output or DC-output UPS", "Internal FAT",
       tf(L("Operate at 25, 50, 75, and 100 percent load and compare UPS-reported output current against calibrated meter/shunt/probe/analyzer, each phase if applicable.")),
       tf(L("Pass if reported output current is within +/-"), F("current_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("current_measurement_tolerance_a", "0.0"), L(" A, whichever is greater.")),
       "Output current comparison table.", []),
    mr("Internal FAT", "UPS-INT-008", "Input power factor measurement accuracy", "Internal FAT / measurement accuracy", "AC-input UPS", "Internal FAT",
       tf(L("Operate at configured load points including 25, 50, 75, and 100 percent where practical; compare UPS-reported input PF and lead/lag state to calibrated analyzer.")),
       tf(L("Pass if reported PF is within +/-"), F("pf_tolerance", "0.00"), L(" PF and lead/lag sign is correct.")),
       "PF comparison table.", []),
    mr("Internal FAT", "UPS-INT-009", "Output power factor measurement accuracy", "Internal FAT / measurement accuracy", "AC-output UPS", "Internal FAT",
       tf(L("Operate at load points with unity, 0.8 lagging, and 0.9 leading PF where available; compare UPS-reported output PF to calibrated analyzer.")),
       tf(L("Pass if reported PF is within +/-"), F("pf_tolerance", "0.00"), L(" PF and lead/lag state is correct.")),
       "Output PF comparison table.", []),
    mr("Internal FAT", "UPS-INT-010", "Battery voltage measurement accuracy", "Internal FAT / battery measurement", "Battery-backed UPS", "Internal FAT",
       tf(L("Run in battery mode at configured load points including 50 and 100 percent where practical; compare UPS/BMS-reported string voltage to calibrated meter at approved sense points.")),
       tf(L("Pass if reported battery voltage is within +/-"), F("voltage_measurement_tolerance_pct", "0"), L(" percent or +/-"), F("voltage_measurement_tolerance_v", "0.0"), L(" V, whichever is greater.")),
       "Battery voltage comparison table.", []),
    mr("Internal FAT", "UPS-INT-011", "Battery current measurement accuracy", "Internal FAT / battery measurement", "Battery-backed UPS", "Internal FAT",
       tf(L("Measure battery current during discharge and charge; compare UPS-reported current and sign convention to calibrated shunt/clamp/battery cycler.")),
       tf(L("Pass if reported battery current is within +/-"), F("battery_current_tolerance_pct", "0"), L(" percent or +/-"), F("battery_current_tolerance_a", "0.0"), L(" A, whichever is greater, and sign is correct.")),
       "Battery current comparison table.", []),
    mr("Internal FAT", "UPS-INT-012", "Battery power calculation accuracy", "Internal FAT / battery measurement", "Battery-backed UPS", "Internal FAT",
       tf(L("During battery mode at 50 and 100 percent load, compare UPS-reported battery power to reference battery power calculated from calibrated battery voltage and current.")),
       tf(L("Pass if reported battery power is within +/-"), F("battery_power_tolerance_pct", "0"), L(" percent or +/-"), F("battery_power_tolerance_w", "0"), L(" W, whichever is greater, and sign is correct.")),
       "Battery power comparison table.", []),
    mr("Internal FAT", "UPS-INT-013", "Temperature sensor accuracy", "Internal FAT / thermal instrumentation", "All UPS; lithium BMS temps where applicable", "Internal FAT",
       tf(L("Place calibrated thermocouples/RTDs on critical components and near UPS/BMS sensors. Compare reported temperatures after stabilization.")),
       tf(L("Pass if every required temperature sensor is responsive and within +/-"), F("temp_tolerance_c", "0"), L(" deg C of reference.")),
       "Temperature comparison table and sensor map.", []),
    mr("Internal FAT", "UPS-INT-015", "AC-to-AC efficiency", "Internal FAT / efficiency", "AC-input, AC-output UPS", "Internal FAT",
       tf(L("Measure AC input and AC output power simultaneously at 25, 50, 75, and 100 percent load. Calculate efficiency as output AC power/input AC power x 100.")),
       tf(L("Pass if measured efficiency at each load point meets configured efficiency_min_pct or load-specific approved threshold; default minimum="), F("efficiency_min_pct", "0"), L(" percent.")),
       "Efficiency worksheet and analyzer captures.", []),
    mr("Internal FAT", "UPS-INT-016", "DC-to-AC efficiency", "Internal FAT / efficiency", "Battery-backed AC-output UPS", "Internal FAT",
       tf(L("Run from battery/DC input and measure DC input power and AC output power at 50 and 100 percent load. Calculate AC output/DC input x 100.")),
       tf(L("Pass if DC-to-AC efficiency meets configured load-specific minimum; use engineering-approved threshold, default linked to efficiency_min_pct="), F("efficiency_min_pct", "0"), L(" percent if no separate value exists.")),
       "DC-to-AC efficiency worksheet.", []),
    mr("Internal FAT", "UPS-INT-017", "Battery runtime estimate accuracy", "Internal FAT / runtime estimate", "Battery-backed UPS", "Internal FAT",
       tf(L("At configured load, record predicted runtime from LCD/GUI and, when SNMP is in scope, OID 1.3.6.1.2.1.33.1.2.3. Remove input power and measure actual runtime to shutdown/end point.")),
       tf(L("Pass if predicted runtime is within +/-"), F("runtime_tolerance_pct", "0"), L(" percent or +/-"), F("runtime_tolerance_min", "0"), L(" min of measured runtime, whichever is greater.")),
       "Predicted and measured runtime log.", []),
    mr("Internal FAT", "UPS-INT-018", "Bypass transient behavior scope capture", "Internal FAT / oscilloscope waveform", "UPS with bypass capability", "Internal FAT",
       tf(L("At nominal input and representative load, force transfer to bypass by approved method and capture output voltage/current waveform.")),
       tf(L("Pass if bypass transient <="), F("bypass_transient_limit_pct", "0"), L(" percent, output interruption <="), F("bypass_interruption_limit_ms", "0"), L(" ms, and recovery to steady-state band <="), F("recovery_band_ms", "0"), L(" ms unless product spec differs.")),
       "Bypass waveform capture and cursor measurements.", []),
    mr("Internal FAT", "UPS-INT-019", "Output load-step transient scope capture", "Internal FAT / oscilloscope waveform", "AC-output UPS", "Internal FAT",
       tf(L("Step load 25->75 percent and 75->25 percent plus product worst-case steps. Capture output waveform and measure peak deviation/recovery.")),
       tf(L("Pass if deviation <="), F("transient_deviation_v_limit", "0.00"), L(" V and recovery to "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V occurs within "), F("recovery_band_ms", "0"), L(" ms.")),
       "Load-step waveform files.", []),
    mr("Internal FAT", "UPS-INT-020", "Component thermal margin assessment", "Internal FAT / thermal design margin", "All UPS", "Internal FAT",
       tf(L("Complete prerequisite gate PG-007 Thermal sensor map approval and populate the Critical Components sheet with component rating, sensor location, airflow/orientation, ambient derating method, and worst-case state. Instrument those components and operate to thermal steady state. Calculate margin = component max rated temp - (measured temp + (UPS max ambient - test ambient)).")),
       tf(L("Pass if every populated critical component row is below its controlled max rating and calculated thermal margin >="), F("thermal_margin_min_c", "0"), L(" deg C; fail any blank required component rating/sensor location or margin below limit.")),
       "Thermal map, Critical Components sheet, component rating evidence, margin calculation.", []),
    mr("Internal FAT", "UPS-INT-021", "Worst-case steady-state thermal test", "Internal FAT / thermal worst case", "All UPS", "Internal FAT",
       tf(L("Using the approved Critical Components sheet and PG-007 sensor map, configure low line "), F("input_voltage_low_v", "0.0"), L(" V, 100 percent load "), F("output_power_w", "0"), L(" W, battery charging enabled, and worst-case airflow/orientation. Operate to thermal steady state.")),
       tf(L("Pass if all critical components remain below their controlled max rated temperature with margin >="), F("thermal_margin_min_c", "0"), L(" deg C, charger/battery worst-case state matches the approved setup, and no unexpected thermal protection trip occurs.")),
       "Worst-case thermal data, Critical Components sheet, airflow/orientation record.", []),
    mr("Internal FAT", "UPS-INT-022", "LCD display logic and functional check", "Internal FAT / local HMI", "UPS with LCD/display", "Internal FAT",
       tf(L("Exercise every LCD screen/menu/status/alarm page and verify pixel/segment test, icons, units, scaling, value updates, alarms, and setting confirmation/lockout logic.")),
       tf(L("Pass if every screen, icon, value, unit, and menu transition matches the controlled HMI specification/service manual/menu map, and measured displayed values meet the governing measurement tolerance.")),
       "LCD checklist, photos/video, value comparison.", []),
    mr("Internal FAT", "UPS-INT-023", "BMS parameter accuracy for lithium batteries", "Internal FAT / lithium BMS", "Lithium UPS", "Internal FAT",
       tf(L("Query BMS over configured interface. Verify cell voltages, pack voltage, temperatures, SOC/SOH, cycle count, balancing, charge/discharge limits, and fault flags.")),
       tf(L("Pass if required BMS parameters respond and meet tolerances: cell voltage +/-"), F("cell_voltage_tolerance_mv", "0"), L(" mV, temp +/-"), F("cell_temp_tolerance_c", "0"), L(" deg C, SOC +/-"), F("soc_tolerance_pct", "0"), L(" percent; induced fault flags assert/clear correctly.")),
       "BMS capture, external measurements, induced state log.", []),
    mr("Internal FAT", "UPS-INT-024", "UPS event log accuracy", "Internal FAT / event logging", "UPS with event logging", "Internal FAT",
       tf(L("Trigger input loss/return, battery mode, bypass, overload, low battery, over-temp if safely simulated, shutdown, communication, and alarm events. Verify text, order, timestamp, and retention.")),
       tf(L("Pass if every triggered event is logged with correct description/order and timestamp within +/-"), F("log_timestamp_tolerance_s", "0"), L(" s; retention must survive power cycle when required.")),
       "Event log export and trigger table.", []),
    mr("Internal FAT", "UPS-INT-025", "UPS alarm and status indication verification", "Internal FAT / alarms and status", "All UPS", "Internal FAT",
       tf(L("Force or simulate each configured alarm/status condition by approved safe methods and verify LED/LCD, relay contact, serial/debug GUI, event log behavior, and SNMP status/trap by numeric OID address where SNMP is required.")),
       tf(L("Pass if each alarm/status asserts within <="), F("alarm_response_time_s", "0.0"), L(" s on local interfaces, maps to correct message/contact/numeric OID/trap, logs correctly, and clears correctly.")),
       "Alarm matrix, interface captures, clear/reset evidence.", []),
]


MATRIX_ROWS: List[MatrixRow] = STANDARD_ROWS + INTERNAL_ROWS


def ul(section: str, test_id: str, name: str, source_ref: str, applies: str,
       classification: str, procedure: str, criteria: str, evidence: str,
       source_files: Sequence[str] = (UL_DOC,), notes: str = "") -> MatrixRow:
    return MatrixRow(section, test_id, name, source_ref, applies, classification,
                     procedure, criteria, evidence, source_files, "", notes)


UL_ROWS: List[MatrixRow] = [
    # UL 60950-1 (Part A) - T-01..T-35
    ul("UL 60950-1", "T-01", "Marking and instructions verification", "Clause 1.5, 1.6, 1.7", "AC and DC", "Standard",
       "Visually inspect the equipment and accompanying documentation for required markings: manufacturer name/trademark, model designator, rated voltage(s), rated frequency, rated current or VA, nature of supply (AC/DC), Class II symbol if applicable, safety warnings, fuse ratings adjacent to non-user-replaceable fuses, and protective earth symbol where applicable.",
       "Pass if all required marks are present and legible at 0.3 m with normal vision, rated electrical values match the sample's nameplate and design records, warnings are in destination-market language, and instructions cover safe installation, operation, user maintenance, and disposal. Fail any absent, illegible, ambiguous, or documentation-contradicted marking.",
       "Nameplate photo, marking checklist, instruction-manual review."),
    ul("UL 60950-1", "T-02", "Construction inspection", "Clause 1.7", "AC and DC", "Standard",
       "Disassemble one sample and inspect enclosure material, mounting of internal components, routing/securing of conductors, identification of safety-critical components (fuses, X/Y caps, optocouplers, transformers), and compliance of those components with their referenced standards.",
       "Pass if all safety-critical components carry a recognized certification mark with ratings >= application requirements and wiring is secured against displacement that could reduce clearance/creepage below required minima. Fail use of uncertified safety-critical components, undersized ratings, or wiring that can move into a hazardous location under normal handling.",
       "Disassembly photos, BOM with certification mark traceability, wiring/routing inspection."),
    ul("UL 60950-1", "T-03", "Access to energized parts", "Clause 2.1.1.1", "AC and DC", "Standard",
       "Apply the IEC 61032 articulated test finger (Test Probe B) with 10 N +/- 1 N to every opening accessible to the user, including after removal of user-detachable parts. For openings smaller than the test finger, apply the straight unjointed test pin (Test Probe 13) without force.",
       "Pass if the test finger cannot contact any part at hazardous voltage (>42.4 V peak AC, >60 V DC, with stored energy >= 20 J, or capable of >= 240 VA continuous), and the test pin cannot contact any bare ELV or hazardous-voltage part through the opening. Fail if either probe touches a hazardous-voltage part or an SELV part separated from hazardous voltage by only basic insulation.",
       "Test probe records, opening-by-opening inspection log."),
    ul("UL 60950-1", "T-04", "Capacitor discharge after disconnection", "Clause 2.1.1.5", "AC and DC", "Standard",
       "Operate the equipment at rated voltage. Disconnect the plug from the mains at the peak of the supply waveform. Measure the voltage between supply pins of the plug 1 s after disconnection (2 s if a tool-required disconnect).",
       "Pass if residual voltage <= 60 V at the specified time, OR stored energy <= 45 uJ. Fail if both residual voltage > 60 V and energy > 45 uJ at the measurement time.",
       "Oscilloscope capture at the supply pins after disconnect."),
    ul("UL 60950-1", "T-05", "SELV circuit verification", "Clause 2.2", "AC and DC", "Standard",
       "Measure voltage between any two conductors of the SELV circuit and between any SELV conductor and earth, under normal operation and under each single-fault condition (basic insulation short, component open/short per 5.3).",
       "Pass if voltage <= 42.4 V peak or 60 V DC under normal conditions and <= 71 V peak or 120 V DC for no more than 200 ms under fault conditions. Fail if voltage exceeds the limits above for longer than allowed.",
       "DMM/scope captures of SELV conductors under normal and fault conditions."),
    ul("UL 60950-1", "T-06", "TNV circuit verification", "Clause 2.3", "AC and DC", "Standard",
       "Classify the circuit as TNV-1, TNV-2, or TNV-3 by measuring (a) operating voltage, (b) presence/absence of overvoltages from the telecom network, and (c) means of separation from hazardous voltages.",
       "Pass if the circuit meets all voltage limits for its declared TNV class under normal and single-fault conditions, with separation from hazardous voltage and from SELV circuits required for that class. Fail if voltage exceeds the TNV class limits or insufficient separation is provided.",
       "TNV classification worksheet, voltage measurements, separation evidence."),
    ul("UL 60950-1", "T-07", "Limited current circuit", "Clause 2.4", "AC and DC", "Standard",
       "Measure steady-state current through a 2000 ohm resistor connected between accessible parts and earth (or between any two accessible parts).",
       "Pass if for f <= 1 kHz: <= 0.7 mA peak AC or <= 2 mA DC; for f > 1 kHz: <= 0.7 mA x f(kHz) max 70 mA peak; for circuits > 450 V peak: stored charge <= 45 uC. Fail any limit exceeded.",
       "Current measurement record with frequency band noted."),
    ul("UL 60950-1", "T-08", "Limited Power Source (LPS) verification", "Clause 2.5", "AC and DC", "Standard",
       "Load the source with a variable resistor adjusted to draw maximum power, and measure open-circuit voltage Uoc, short-circuit current Isc, and apparent power S after 5 s and 60 s under both normal and single-fault conditions.",
       "Pass if the source meets one of the LPS tables in 2.5: Inherently limited -> Uoc <= 30 V, Isc <= 8 A, S <= 100 VA; OR limited by overcurrent device -> Uoc <= 30 V, S <= 100 VA, overcurrent device rated <= 5 A and not bypassable. Fail any parameter exceeded under any tested condition.",
       "LPS measurement table with Uoc/Isc/S at 5 s and 60 s."),
    ul("UL 60950-1", "T-09", "Protective earthing continuity", "Clause 2.6.3", "AC and DC", "Standard",
       "Inject >= 25 A AC (or 1.5 x rated current, whichever is higher) at <= 12 V open-circuit between the protective earth pin and each accessible conductive part bonded to earth, for at least 60 s. Measure resistance.",
       "Pass if measured resistance <= 0.1 ohm excluding the power cord (<= 0.2 ohm with the cord included). Fail if resistance exceeds the limit or any conductive part that should be earth-bonded reads open.",
       "Bonding tester record, point-to-point resistance map."),
    ul("UL 60950-1", "T-10", "Protective bonding impedance", "Clause 2.6.3.4", "AC and DC", "Standard",
       "For equipment relying on protective bonding to limit voltage during a fault, apply rated input current through the bonding path and measure the voltage drop. Calculate impedance.",
       "Pass if bonding is sized such that voltage drop during a fault stays within the equipment's prospective fault current rating for the time required by the upstream protective device. Fail if bonding overheats, opens, or develops > 30 V drop within the protection clearing time.",
       "Voltage drop record, impedance calculation, upstream OCPD coordination."),
    ul("UL 60950-1", "T-11", "Overcurrent protection in primary circuits", "Clause 2.7.1", "AC and DC", "Standard",
       "Inspect the primary circuit for overcurrent and short-circuit protection devices. Verify ratings against the prospective fault current and steady-state load. Simulate a primary short and measure clearing time.",
       "Pass if a listed/certified protective device of correct rating is present in each ungrounded primary conductor (line conductor only for single-phase) and the device clears the fault without enclosure rupture, sustained flame, or hazardous emission. Fail missing protection, undersized device, or failure to clear within ratings.",
       "Protection device datasheets, clearing-time waveform."),
    ul("UL 60950-1", "T-12", "Safety interlock function", "Clause 2.8", "AC and DC", "Standard",
       "Operate every safety interlock (covers, doors, drawers) through its full mechanical range while measuring the controlled hazard (voltage/radiation/moving part). Apply 10,000 cycles to interlocks subject to user operation. After cycling, repeat the function test.",
       "Pass if the interlock removes the hazard within the specified time before the user can access the hazardous region, still meets the original function after 10,000 cycles, and cannot be defeated without a tool. Fail if the hazard is accessible while the interlock indicates safe, the interlock fails before completing the cycle test, or it can be defeated without a tool.",
       "Cycle log, function check before/after 10,000 cycles, defeat-attempt record."),
    ul("UL 60950-1", "T-13", "Clearance and creepage distances", "Clause 2.9, 2.10", "AC and DC", "Standard",
       "Identify each insulation as functional, basic, supplementary, double, or reinforced. Measure clearance (shortest air path) and creepage (shortest surface path) between each pair of conductors. Compare against Tables 2K-2M based on working voltage, pollution degree, material group, and overvoltage category.",
       "Pass if every measured distance >= the table minimum for the assigned insulation class. Fail any distance below the required minimum.",
       "Per-insulation worksheet with measured clearance/creepage and table reference."),
    ul("UL 60950-1", "T-14", "Mains supply connection", "Clause 3.2", "AC and DC", "Standard",
       "For pluggable equipment, verify cord ratings, length, plug type, and strain relief. For permanently connected equipment, verify the supply terminals, conductor sizing range, and the presence of a disconnect device.",
       "Pass if cord and plug are rated >= equipment input rating, conductor >= minimum CSA from Table 3B, and strain relief withstands 60 N pull and 0.25 Nm torque without displacement > 2 mm or visible conductor damage. Fail undersized/unrated cordset, failed strain relief, or supply terminals that cannot accommodate required conductors.",
       "Cordset spec sheet, strain-relief pull/torque record."),
    ul("UL 60950-1", "T-15", "Wiring terminals — pull and torque", "Clause 3.3", "AC and DC", "Standard",
       "Install conductors of minimum and maximum cross-section into each terminal. Apply the screw torque specified in Table 3D. For pillar/post terminals, pull each conductor with the force in Table 3E for 1 minute.",
       "Pass if the conductor is not displaced, conductor strands are not damaged, and the terminal is not deformed or cracked. Fail pull-out, strand damage reducing effective CSA, stripped thread, or cracked insulating material.",
       "Torque record, post-test conductor and terminal inspection."),
    ul("UL 60950-1", "T-16", "Disconnect device verification", "Clause 3.4", "AC and DC", "Standard",
       "Identify the disconnect device. Verify accessibility, marking, contact gap, and pole count.",
       "Pass if the disconnect disconnects all current-carrying conductors of the supply (or only the line for single-phase to earthed neutral), has a minimum 3 mm contact gap, is accessible, and is clearly identified. Fail no disconnect, inaccessible disconnect, insufficient gap, or failure to break required poles.",
       "Disconnect identification, contact gap measurement, accessibility photo."),
    ul("UL 60950-1", "T-17", "Stability (tip/tilt)", "Clause 4.1", "AC and DC", "Standard",
       "Place equipment on a 10 deg inclined plane in its least favorable orientation with doors/drawers closed and again with them open. Then apply a 250 N downward force to any horizontal surface >= 1 m above the floor.",
       "Pass if the equipment does not overbalance under either test. Fail if the equipment tips over.",
       "Inclined-plane setup photos, force-application record."),
    ul("UL 60950-1", "T-18", "Steady force test (10/30/100/250 N)", "Clause 4.2.1", "AC and DC", "Standard",
       "Apply, through a flat circular face of 30 mm diameter for 5 s: 10 N to any user-touchable part, 30 N to small parts the user might press, 100 N to enclosure parts likely to be pushed, and 250 N to external enclosure surfaces.",
       "Pass if after each force application there is no access to hazardous parts via the test probe, no reduction of clearance/creepage below required minima, and no permanent deformation that compromises safety. Fail enclosure rupture, hazardous-part access, or insulation distances below minima.",
       "Force application log, post-application probe and distance checks."),
    ul("UL 60950-1", "T-19", "Impact test (steel ball / pendulum)", "Clause 4.2.2", "AC and DC", "Standard",
       "Drop a 50 mm diameter, 500 g smooth steel ball from 1.3 m onto every external surface that could be impacted in normal use. Alternatively, swing the ball as a pendulum to deliver the same energy on vertical surfaces.",
       "Pass if no live part becomes accessible per T-03, no insulation distance drops below the minimum, and no cracks breach the fire enclosure. Fail any hazard becoming accessible, distances violated, or fire-enclosure breach.",
       "Impact location map, post-impact probe and inspection record."),
    ul("UL 60950-1", "T-20", "Drop test", "Clause 4.2.3", "Direct-plug-in or hand-held UPS only", "Standard",
       "For direct-plug-in and hand-held equipment, drop the equipment three times onto a hardwood surface at least 13 mm thick over concrete, from a height of 1 m (direct-plug-in) or 750 mm (hand-held > 1 kg).",
       "Pass if after the drop there is no exposure of hazardous parts, no loss of earth bonding, and the equipment still passes the dielectric strength test (T-28). Fail if any of the above conditions is violated.",
       "Drop fixture photos, post-drop functional and dielectric record."),
    ul("UL 60950-1", "T-21", "Stress relief of moldings", "Clause 4.2.4", "AC and DC", "Standard",
       "Place one complete sample in an air oven at 70 deg C, or 10 K above the highest temperature recorded in T-23 (whichever is higher), for 7 hours. Allow to cool to room ambient.",
       "Pass if there is no shrinkage, distortion, or cracking that exposes hazardous parts or reduces clearance/creepage below the required minima. Fail visible deformation that creates a safety violation.",
       "Oven profile log, before/after dimensional photos."),
    ul("UL 60950-1", "T-22", "Hazardous moving parts", "Clause 4.4", "AC and DC", "Standard",
       "With covers in their normal operating position, attempt access to moving parts using the test finger and the test pin. Where access is possible only with a tool, verify warning markings are present.",
       "Pass if no injury-capable moving part is reachable without a tool, and where access requires a tool the equipment carries a warning compliant with 1.7.2. Fail accessible hazardous moving part or missing warning.",
       "Access attempt log, warning-label photos."),
    ul("UL 60950-1", "T-23", "Temperature rise during normal operation", "Clause 4.5.1", "AC and DC", "Standard",
       "Operate equipment continuously at the worst-case operating point in the worst-case orientation in an ambient of 25 deg C (or the manufacturer's documented maximum). Record steady-state temperature of every part listed in Table 4B using thermocouples or thermal indicators.",
       "Pass if each measured part is at or below the value in Table 4B (e.g., insulation Class A 90 deg C, Class B 110 deg C; transformer winding limits; handle/knob 60 deg C metal / 85 deg C non-metal). Fail any Table 4B temperature exceeded.",
       "Thermocouple map, time-temperature log, Table 4B comparison."),
    ul("UL 60950-1", "T-24", "Resistance to abnormal heat (ball-pressure)", "Clause 4.5.2", "AC and DC", "Standard",
       "Per IEC 60695-10-2, apply a 20 N force via a 5 mm steel ball to a flat surface of each non-metallic part supporting current-carrying parts. Test at (T-rise + 15 K) but not less than 75 deg C for insulating supports and 125 deg C for parts holding live parts in position. Duration 1 hour.",
       "Pass if the resulting impression <= 2 mm diameter. Fail if the impression > 2 mm.",
       "Ball-pressure fixture record, post-test impression measurement."),
    ul("UL 60950-1", "T-25", "Top, side, and bottom openings", "Clause 4.6", "AC and DC", "Standard",
       "Measure all openings in the fire enclosure for size, location, and shape. For top openings, verify they exclude vertically falling debris (slat test). For bottom openings, verify they prevent escape of burning material onto combustible surfaces.",
       "Pass if openings meet the dimensional/configurational requirements of 4.6 (e.g., bottom holes <= specified diameter or shielded by a baffle; top openings have a louvre angle that excludes vertical entry of debris). Fail openings outside the geometry permitted by 4.6.",
       "Opening dimensional drawing, slat-test photos."),
    ul("UL 60950-1", "T-26", "Flammability of materials (V-1, HB, 5VA)", "Clause 4.7", "AC and DC", "Standard",
       "For each enclosure or internal part performing a fire-containment role, verify material flammability rating from supplier data and the UL/IEC listing card. Required minima per 4.7.3: movable equipment fire enclosure V-1 or 5VA depending on opening configuration; stationary equipment fire enclosure may be HB for some configurations; parts within fire enclosure V-2 minimum (some HB allowed by area limits).",
       "Pass if every material's listed flammability rating >= the minimum required by 4.7 for that location. Fail any material with a rating below the required minimum, or rating not traceable to a recognized certification.",
       "Material BOM with UL Yellow Card references."),
    ul("UL 60950-1", "T-27", "Touch current and protective conductor current", "Clause 5.1", "AC and DC", "Standard",
       "Connect the IEC 60990 measuring network between accessible parts and earth (touch current) and between the protective conductor pin of the appliance inlet and the network (protective conductor current). Operate equipment at 1.06 x rated voltage. Measure under normal conditions and each single-fault condition listed in 5.1.",
       "Pass per Table 5A: Class I pluggable Type A handheld <= 0.75 mA; Class I pluggable Type A stationary <= 3.5 mA; Class I pluggable Type B <= 3.5 mA (or manufacturer-labelled value up to 5% of input current with warning marking); Class II <= 0.25 mA. Fail any reading exceeding Table 5A limits.",
       "IEC 60990 network readings, fault-condition log."),
    ul("UL 60950-1", "T-28", "Electric strength (hi-pot)", "Clause 5.2", "AC and DC", "Standard",
       "Apply AC test voltage from Table 5B (or DC equivalent = 1.414 x AC value) between insulations for 60 s (or 1 s with 120% of the 60 s value for production line). Typical: basic/supplementary across mains 1500 V AC for <= 130 V mains, 3000 V AC for <= 250 V mains; reinforced/double 3000 V AC for <= 130 V, 4000 V AC for <= 250 V.",
       "Pass if there is no breakdown or flashover and leakage current does not trip the test set at the configured limit (typically <= 10 mA for AC). Fail breakdown, sustained arcing, or visible damage to the insulation.",
       "Hi-pot tester record, ramp/dwell settings, leakage trip log."),
    ul("UL 60950-1", "T-29", "Abnormal operating / fault simulation", "Clause 5.3", "AC and DC", "Standard",
       "Simulate, one at a time, each abnormal/fault condition the equipment may experience: blocked ventilation openings (cover with single layer of cheesecloth and operate until thermal stability or until protection operates), motor stall, output short, output overload (110, 125, 150% of rated until stable or protective device operates), and component faults per 5.3.7 (short or open every component whose failure could create a hazard).",
       "Pass per 5.3.9: no emission of molten metal, burning insulation, or flame from the equipment; no charring of the cheesecloth wrap; touch current remains within Table 5A limits; hi-pot per 5.2 still passes after the test; temperatures on parts in Table 5C do not exceed abnormal limits. Fail flame escape, molten-metal escape, cheesecloth ignition, dielectric breakdown, or temperature limits exceeded.",
       "Per-fault log, cheesecloth wrap photos, post-test dielectric record."),
    ul("UL 60950-1", "T-30", "Component short / open simulation", "Clause 5.3.7", "AC and DC", "Standard",
       "For each safety-critical component identified in design records (transformer, capacitor across primary, transistor in primary, optocoupler, etc.), simulate (a) short across its terminals and (b) open of one terminal. Run for the time required to reach a stable end-state or for protective-device operation.",
       "Pass per T-29 criteria (no molten metal/flame escape, no cheesecloth charring, touch current within Table 5A, hi-pot per 5.2 still passes, Table 5C abnormal temps not exceeded). Fail per T-29.",
       "Component fault matrix with results per component."),
    ul("UL 60950-1", "T-31", "TNV interface to telecom network", "Clause 6", "UPS with telecom port", "Standard",
       "For products with a port connecting to a telecommunication network, verify the port circuitry classification (TNV-1, -2, or -3), separation from SELV and from hazardous voltage, and resistibility against the surge specified in Annex Q / ITU-T K.21.",
       "Pass if the port meets the separation, dielectric, and surge requirements for its declared TNV class and shows no flame, smoke, or persistent damage after the surge test. Fail insufficient separation, dielectric failure, or persistent malfunction creating a safety risk after surge.",
       "Port classification record, dielectric and surge results."),
    ul("UL 60950-1", "T-32", "Voltage surge test (telecom ports)", "Annex Q", "UPS with telecom port", "Standard",
       "Apply the 10/700 us impulse at 1.5 kV (basic) or 4 kV (enhanced) between tip-ring and between tip/ring and earth, ten impulses per polarity, at minimum 1 minute intervals.",
       "Pass if after surge there is no fire, no shock hazard, dielectric strength of separating insulation still meets 5.2, and equipment is either still operational or in a documented safe failure state. Fail any indication of fire, shock hazard, or insulation breakdown.",
       "Surge generator setup, per-impulse log, post-surge dielectric record."),
    ul("UL 60950-1", "T-33", "Permanence of markings (rub test)", "Clause 1.7.2", "AC and DC", "Standard",
       "Rub each required marking by hand for 15 s with a cloth soaked in water, then for 15 s with a cloth soaked in petroleum spirit (aliphatic solvent hexane).",
       "Pass if the marking remains legible and labels remain firmly attached with no edge curling. Fail if marking smears, fades to illegibility, or label lifts/curls.",
       "Pre/post-rub photos of each marking."),
    ul("UL 60950-1", "T-34", "Working voltage measurement", "Clause 2.10.10", "AC and DC", "Standard",
       "Measure RMS and peak working voltage across every insulation under normal operation. Use the measured values when selecting clearance/creepage in T-13 and dielectric voltage in T-28.",
       "Pass if documented working voltage matches measurement within +/- 10%, and resulting insulation distances and dielectric tests use the correct values. Fail if measured working voltage exceeds the value used to size the insulation.",
       "Working voltage measurement table cross-referencing T-13 and T-28."),
    ul("UL 60950-1", "T-35", "Energy hazard (240 VA / 20 J)", "Clause 1.2.13", "AC and DC", "Standard",
       "For each circuit accessible to the user or to service personnel (depending on access category), measure available power between any two conductors and stored energy on any capacitance.",
       "Pass if for operator access available power < 240 VA after 60 s and stored energy < 20 J. For service-access only, hazard markings present and procedure documented. Fail if operator-accessible circuit exceeds 240 VA / 20 J without barrier or interlock.",
       "Energy hazard worksheet per accessible circuit."),
    # UL 1778 (Part B) - U-01..U-25
    ul("UL 1778", "U-01", "Input current at 110% - all modes", "Clause 1.6.2.101", "AC and DC", "Standard",
       "Operate the UPS while delivering maximum rated AC output power and measure input current at AC mains (or DC input for stored-energy mode) in each mode: (a) recharging mode - full output + battery charging current, (b) stored-energy mode - battery only, DC input, (c) bypass mode - load through bypass, (d) normal mode - fully charged battery, primary power.",
       "Pass if measured input current is <= 110% of the rated value in every mode. Fail if input current exceeds 110% of rated in any mode.",
       "Input-current measurements per mode."),
    ul("UL 1778", "U-02", "UPS-specific rating marking", "Clause 1.7.1", "AC and DC", "Standard",
       "Inspect the nameplate for: number of phases (unless single-phase only), rated active output power (W or kW), rated apparent output power (VA or kVA), rated output voltage, rated output current, rated output frequency, short-circuit withstand rating if applicable per 5.101, unbalanced load capability if applicable, and date of manufacture (1.7.1.104) coded so it does not repeat in less than 20 years.",
       "Pass if all required UPS-specific items are present, legible, traceable to design records, and the date code complies with 1.7.1.104. Fail any required item missing, illegible, or non-compliant date code.",
       "Nameplate photo, marking checklist."),
    ul("UL 1778", "U-03", "Output harmonic distortion test", "Clause 1.7.1.101 / Annex DDD", "AC-output UPS", "Standard",
       "Connect the UPS to an adjustable resistive load. Operate at 0, 25, 50, 75, and 100% of rated power. If the inverter does not normally feed the output, conduct the test in stored-energy mode. Measure total RMS of output harmonic voltages (excluding fundamental) and the largest single harmonic.",
       "Pass if total harmonic voltage <= 30% of fundamental RMS AND any single harmonic <= 15% of fundamental RMS; OR the 1.7.1.101 NOTICE marking is applied AND the DDD.4 supplementary component-temperature test shows max temperature does not exceed by more than 5 deg C the value obtained with a sinusoidal supply on the same load. Fail limits exceeded with no compliant marking, or DDD.4 follow-up shows > 5 deg C delta.",
       "Harmonic analyzer per load step, DDD.4 thermal data if invoked."),
    ul("UL 1778", "U-04", "Battery markings and replacement instructions", "Clause 1.7.13", "Battery-backed UPS", "Standard",
       "Verify battery cabinet/compartment markings per 1.7.13.101: battery manufacturer name, catalog number, count, nominal string voltage, nominal capacity, hazard caution label, and (where battery circuit is non-isolated from AC input) the Risk of Electric Shock - Battery Circuit is not isolated from a.c. input warning. Inspect operator manual (1.7.13.104) and service manual (1.7.13.105) for the prescribed disposal and handling cautions.",
       "Pass if all required label content is present on the cabinet AND the cautions appear verbatim (or equivalent) in operator/service documentation. Fail any required item missing or substantively altered.",
       "Battery cabinet photo, manual excerpts."),
    ul("UL 1778", "U-05", "Backfeed protection", "Clause 2.1.101 / Annex FFF", "AC-output UPS", "Standard",
       "Operate the UPS in stored-energy mode at both no-load and full-load. With the AC input plug or terminals disconnected, apply each single-fault condition identified by circuit analysis (per 5.3.7/RD and Annex FFF, including phase-to-earth load faults). Use the IEC 60990 measuring network (Annex D/RD) to measure current between AC input terminals.",
       "Pass: Pluggable Type A - backfeed protection clears within 1 s of input disconnection; measured current <= 3.5 mA under normal/single-fault, OR open-circuit voltage <= 30 V RMS / 42.4 V peak / 60 V DC (current waived). Permanently connected / Pluggable Type B - same current limit; protection operates within 15 s; PE remains connected during measurement. Mechanical backfeed - clearance air gap meets basic insulation per Table 2M/RD (>= 0.7 mm for < 150 V RMS, >= 1.4 mm for 150-300 V RMS); reinforced if output is chassis-grounded. Electronic backfeed - single-fault tolerant; inverter disables on fault detection. Fail any current/voltage/clearance/timing requirement violated under any tested fault condition.",
       "Backfeed analysis per fault, IEC 60990 readings, timing capture."),
    ul("UL 1778", "U-06", "Bonding conductor sizing", "Clause 2.6.3.3 / Table 2.6.3.3", "AC and DC", "Standard",
       "Identify the largest ungrounded conductor in each circuit (or equivalent for parallel conductors) and measure the cross-sectional area of the corresponding bonding conductor.",
       "Pass if bonding conductor size >= value in Table 2.6.3.3 for the circuit's ampacity (e.g., 14 AWG Cu / 12 AWG Al for 20 A; 8 AWG Cu / 6 AWG Al for 100 A; 1/0 Cu / 3/0 Al for 800 A; 800 kcmil Cu / 1250 kcmil Al for 6000 A). Fail any bonding conductor below the tabulated minimum.",
       "Per-circuit conductor sizing worksheet."),
    ul("UL 1778", "U-07", "Earthing resistance - high-current (>16 A)", "Clause 2.6.3.4", "UPS > 16 A", "Standard",
       "For equipment with a protective current rating > 16 A, inject 200% of the protective current rating up to 500 A max for the duration in Table 2E. For Class I Pluggable Type A, verify the equipotential-bonding terminal accommodates external Class I equipment (including external battery cabinets) even when the UPS's primary protective conductor is disconnected.",
       "Pass if the bonding path remains intact, resistance <= 0.1 ohm (excluding cord), and any separately derived output is marked accordingly. Fail bonding open, resistance exceeded, or missing separately-derived-source marking.",
       "High-current bonding test record, separately-derived-source marking photo."),
    ul("UL 1778", "U-08", "Battery supply overcurrent protection", "Clause 2.7.101", "Battery-backed UPS", "Standard",
       "For an internal battery, verify a listed protective device is located adjacent to the battery connection point, upstream of any component that could fail short (capacitor, semiconductor). For an external battery, confirm the installation manual specifies the rating and that the conductor ampacity between UPS and battery meets 3.2/RD.",
       "Pass if internal battery has a protective device present and located before any short-failure-prone component with rating coordinating with 5.3 abnormal test results; external battery installation manual specifies device rating and conductor sizing; for permanently connected external battery cabinets, the device is a branch-circuit type. Fail missing or misplaced device, undersized rating, or absent installation instructions for external batteries.",
       "Battery OCP location photo, installation-manual excerpt."),
    ul("UL 1778", "U-09", "Service-person protection - covers, guarding, capacitor discharge", "Clause 2.8.101", "AC and DC", "Standard",
       "With the UPS energized, simulate service activities: opening covers, adjusting controls with a screwdriver, resetting trips, accessing components for measurement. Apply the IEC 61032 test finger (Figure 2A/RD) per 2.8.101.4. For capacitor banks (2.8.101.7), measure terminal voltage vs. time after de-energization.",
       "Pass if no test-finger access to hazardous voltage or energy parts behind covers, doors, or adjacent to adjustment points; capacitor bank discharges to a safe level within 10 s OR a warning label is fitted stating discharge time (max 5 min) is required before service; internal batteries are arranged to minimize shock and short-circuit risk during replacement. Fail accessible hazardous part, missing capacitor discharge warning where time > 10 s, or unsafe battery arrangement.",
       "Service simulation photos, capacitor discharge curve, warning label record."),
    ul("UL 1778", "U-10", "Stability with and without batteries", "Clause 4.1", "Battery-backed UPS", "Standard",
       "Repeat the UL 60950-1 stability test (T-17) twice: once with batteries installed and once with batteries removed (or with the heaviest battery configuration the UPS supports vs. lightest).",
       "Pass if the equipment remains stable on a 10 deg inclined plane and under the 250 N force in both configurations. Fail tip-over in either configuration.",
       "Stability run records for both battery configurations."),
    ul("UL 1778", "U-11", "Battery compartment ventilation (hydrogen)", "Clause 4.3.8.101 / Annex HHH", "Vented-battery UPS", "Standard",
       "For vented batteries, operate the battery at the overcharge condition of 4.3.8.101.2.5 / 5.3.102 with the fan or filter blocked per 5.3.101. Sample the atmosphere inside the battery enclosure at 2, 4, 6, and 7 hours using an aspirator bulb at the location of highest expected concentration (uppermost portion if hydrogen). Verify arcing parts (switch/relay/breaker contacts) are not located inside the vented-battery compartment.",
       "Pass if maximum hydrogen concentration <= 2% by volume at any sample (HHH.7) AND <= 1% steady state (HHH.5), and no arcing parts are within the vented-battery enclosure (HHH.3). Gas-generation data from UL 1973 Overcharge Thermal Runaway Test may be used per HHH.7A. Fail any sample exceeding limits or arcing parts found inside the vented-battery compartment.",
       "H2 sample log, UL 1973 data if used, arcing-part inspection record."),
    ul("UL 1778", "U-12", "Temperature limits incl. stored-energy-mode override", "Clause 4.5.3.101 / Tables 4.5.3.101A & B", "AC and DC", "Standard",
       "Run T-23 temperature rise in normal operation against Table 4.5.3.101A. For UPS with limited stored-energy duration and no provision for added batteries, run stored-energy mode immediately after thermal stability in normal mode and record winding temperatures at the end of stored-energy operation. The override applies only if (a) stored-energy mode <= 60 min AND (b) recharge time >= 8 x stored-energy duration.",
       "Pass: Normal mode - all parts at or below Table 4.5.3.101A limits (e.g., Class A insulation 100 deg C by thermocouple, Class B 110 deg C, Class F 130 deg C). Stored-energy override (if invoked) - winding temperatures at end of stored-energy operation do not exceed Table 4.5.3.101B (e.g., Class 105 winding <= 117 deg C; Class 155 <= 161 deg C; Class 220 <= 206 deg C). Fail any limit exceeded, or override invoked when duration/recharge ratio doesn't qualify.",
       "Thermocouple log normal mode, end-of-stored-energy winding readings."),
    ul("UL 1778", "U-13", "Top-opening 5 mm rule over hazardous voltage", "Clause 4.6.1", "AC and DC", "Standard",
       "Inspect every top opening of the fire/electrical enclosure located vertically above bare hazardous-voltage parts. Measure each opening dimension.",
       "Pass if no top opening exceeds 5 mm in any dimension over hazardous-voltage parts, OR a tray/baffle prevents vertical access (Figure 4B/RD), OR enclosure height exceeds 1.8 m. Fail opening > 5 mm directly above a bare hazardous-voltage part with no construction to prevent vertical access.",
       "Per-opening measurement, baffle/height evidence."),
    ul("UL 1778", "U-14", "Short-circuit withstand rating verification", "Clause 5.101 / Annex NNN", "UPS with SCWR > 5 kA", "Standard",
       "If marked > 5 kA (the default no-test rating), test per NNN.3.8. Power factor per Table NNN.3 (0.5 for <= 10 kA; 0.3 for 10-20 kA; 0.2 for > 20 kA). Closing angle per Table NNN.4 (0 deg single-phase; -13/+13/+/-13 deg for three-phase A/C/B respectively, +/- 10 deg tolerance). Run three test variants: (a) with rectifier + inverter active (NNN.3.8.2), (b) without rectifier + inverter (bypass-only, NNN.3.8.3), (c) maintenance bypass closing/opening/dielectric (NNN.3.8.4). Duration per NNN.3.6: until protective device clears, or 1.5 cycles (for 10 kA / <= 400 A MCCB-protected), or >= 3 cycles otherwise. Place a 30 A enclosure fuse on the enclosure per NNN.3.3.2.",
       "Pass per NNN.4 (a)-(m): no flames/burning particles/debris emitted during or after; 30 A enclosure fuse does not open; no arcing between opposite-polarity live parts; enclosure doors/covers remain operational; supplementary covers over breaker handles do not open more than 60 deg from closed; no live parts accessible per 2.1.1.1/RD; no clearance/creepage reduced below RD minima; no conductor pulled from terminals; no damage to switching devices beyond their component standards; no plug-in/draw-out damage; no bus-bar insulator/support/cable-restraint separation; no through-thickness cracks on opposite sides of an insulating base; unit with all switches closed passes 5.2 electric strength (may repeat with a semiconductor device removed if breakdown occurs to that device on first pass). Fail any of (a)-(m) violated.",
       "Short-circuit test current/voltage trace, post-test inspection, dielectric record."),
    ul("UL 1778", "U-15", "Across-the-line capacitor electric strength", "Clause 5.2.101", "UPS with non-listed X/Y caps", "Standard",
       "Applies only to across-the-line capacitors not certified to a recognized component standard listed in Annex III. Apply (1000 V + 2 x rated AC voltage), or DC equivalent, across the capacitor terminals for 1 minute.",
       "Pass if no breakdown. Fail breakdown or sustained arcing.",
       "Per-capacitor hi-pot record."),
    ul("UL 1778", "U-16", "Forced ventilation test (blocked fan / clogged filter)", "Clause 5.3.101", "Fan-cooled UPS", "Standard",
       "Operate the UPS in all modes with the rotor of each blower or fan locked, either one at a time or simultaneously. Then, if filters are present, operate with vent openings approximately 50% blocked, and again 100% blocked (single blower with filter is exempt from full-block). For a vented-battery compartment, the test must satisfy HHH.2, HHH.4, and HHH.5 under blocked-fan / clogged-filter conditions.",
       "Pass if compliance with the general abnormal-fault criteria of 5.3/RD (T-29) AND, where battery is vented, hydrogen concentration is within HHH.5 limits. Fail any T-29 fail criterion triggered, or H2 limits exceeded in vented-battery compartment.",
       "Blocked-fan/filter log, T-29 outcome record, H2 readings if vented."),
    ul("UL 1778", "U-17", "Battery overcharge (7 h at 106% Vin)", "Clause 5.3.102", "Battery-backed UPS", "Standard",
       "With a fully charged battery and AC input adjusted to 106% of nominal voltage, operate the charging circuit for 7 hours. Any operator-adjustable charger control is set to its most severe charging rate.",
       "Pass if no fire, no rupture, no electrolyte ejection, and battery temperatures and pressures remain within the battery's certified limits. Test may be waived if the battery complies with the valve-regulated/vented lead-acid or NiCd requirements in Annex H of UL 1973, or if the UPS includes a regulating circuit that prevents charging current/voltage rise when AC input rises from rated to 106%. Fail battery vents catastrophically, ignites, or escape of electrolyte beyond design.",
       "7-hour overcharge log, battery temperature/pressure trace, waiver evidence if invoked."),
    ul("UL 1778", "U-18", "Output and battery short-circuit", "Clause 5.3.103", "AC and DC", "Standard",
       "With the UPS at maximum rated load and thermally stable, short the DC battery circuit and the AC output separately. For AC output, conduct in every mode of operation that delivers power through the UPS, shorting line-to-line and line-to-neutral (if provided). For DC battery, configurations: (a) UPS with integral battery - battery installed, fully charged, (b) UPS for remote battery - battery disconnected, (c) Remote battery/cabinet - battery installed, fully charged. A battery supply is compliant if the OCPD short-circuit interrupting rating >= max fault current available from the battery AND max stored-energy-mode current does not exceed conductor ampacity.",
       "Pass general 5.3/RD criteria (T-29) plus no battery rupture, no escape of molten material, no fire propagation outside the enclosure, and dielectric per 5.2 still passes. Fail any T-29 fail criterion or battery rupture/fire.",
       "Short-circuit test record, post-test enclosure photos, dielectric record."),
    ul("UL 1778", "U-19", "Output overload - 10% increments", "Clause 5.3.105", "AC-output UPS", "Standard",
       "After thermal stabilization at maximum rated power in the mode that delivers power through the conversion stage, increase the AC load in 10% increments of maximum rated output, holding each increment for 30 minutes, until (a) further change is unlikely or (b) the UPS transfers to bypass mode.",
       "Pass general 5.3/RD criteria; if termination is by branch-circuit OCPD operation or by reliance on AC input OCPD, the required CAUTION marking from instruction-manual item (r) is present. Fail T-29 criteria violated, or reliance on external OCPD without the required CAUTION wording.",
       "Step-load timing log, T-29 outcome, CAUTION marking photo."),
    ul("UL 1778", "U-20", "Capacitor inrush / surge current test", "Annex AAA.1", "UPS with manual battery disconnect onto discharged cap bank", "Standard",
       "With AC input disconnected, battery fully charged, and inverter storage capacitors fully discharged, close the manual battery disconnect to apply battery voltage to the discharged inverter capacitor bank. A DC source >= the available inrush from a fully charged battery may substitute. Exempt if (a) the UPS has no manually operated battery disconnect, or (b) the disconnect will not close onto discharged capacitors without AC input.",
       "Pass general 5.3/RD criteria; no rupture, no fire, no displacement of components, dielectric per 5.2 still passes. Fail any T-29 fail.",
       "Inrush waveform capture, post-test inspection, dielectric record."),
    ul("UL 1778", "U-21", "Electrolytic capacitor reverse-fault test", "Annex AAA.3", "UPS with DC electrolytic inverter-storage caps", "Standard",
       "For a UPS with DC electrolytic inverter-storage capacitors, with input de-energized, install one capacitor in the bank reversed. Energize the equipment; if the inverter is functional, apply rated output load.",
       "Pass general 5.3/RD criteria; the reversed capacitor may rupture but no flame escapes the enclosure and no charring of the cheesecloth wrap. Fail any T-29 fail.",
       "Reverse-cap test setup, video/photos, cheesecloth wrap inspection."),
    ul("UL 1778", "U-22", "Static transfer switch / load-transfer test", "Annex AAA.5 / AAA.7", "UPS with static/relay transfer switch", "Standard",
       "Static-switch fault analysis (AAA.5.3.2): short one power-switching device and fault one control component simultaneously. Repeat with primary energized and de-energized. Static-switch dielectric (AAA.5.3.3): electric strength test with solid-state devices disconnected. Load-transfer test (AAA.7.1): with the bypass AC source displaced 120 deg (3-ph) or 180 deg (1-ph) from the inverter output, transfer the load once at maximum rated AC power.",
       "Pass if no voltage on primary power line under faulted condition (no backfeed via switch); for relay-based transfer (AAA.5.1.2), relay contact rating >= peak current in output short test with overload margin 150% (A-rated) or 600% (hp-rated); after AAA.7.1, solid-state bypass switch continues to operate normally. Fail backfeed, contact welding, switch failure, or continuing malfunction after transfer.",
       "Fault analysis log, dielectric record, transfer-event capture."),
    ul("UL 1778", "U-23", "Control device overload (50 cyc) and endurance (6000 cyc)", "Annex AAA.4.2 / AAA.4.3", "UPS with low-PF control devices", "Standard",
       "For circuits with PF < 75%, unless the device has an HP rating per Table AAA.1 or current rating >= 2x rated input current: Overload (AAA.4.2) - 50 make/break cycles at 150% of max load current at actual PF; 1 s ON / 9 s OFF; enclosure connected via a 3 A fuse to the grounded conductor. Endurance (AAA.4.3) - 6000 make/break cycles at max load current at actual PF; 10 s interval.",
       "Pass if no electrical or mechanical failure; no undue pitting, burning, or welding of contacts; no flashover to enclosure; the 3 A enclosure-fuse does not open. Fail contact welding, failed mechanism, flashover, or fuse opens.",
       "Cycle counter log, post-test contact inspection, 3 A fuse continuity."),
    ul("UL 1778", "U-24", "Bus bar current density, supports, 500-cycle joint test", "Annex AAA.8", "UPS with internal bus bars", "Standard",
       "Inspection: confirm each joint is welded/brazed, current <= 600 A, treated with an oxide-inhibiting compound, or plated (tin/silver/nickel); confirm spring washers per AAA.8.3-AAA.8.6. Current density: confirm bus-bar cross-section meets Table AAA.8.1 / AAA.8.2 (e.g., 225 A copper bus 0.125 x 0.875 in = 0.109 sq in; 800 A copper bus 0.250 x 3.000 in = 0.750 sq in). Temperature: during the 4.5/RD temperature test, bus-bar joint temperature <= 140 deg C (Table AAA.8.3). 500-cycle joint test (AAA.8.13.4): assemble bus bars in series circuit with production-equivalent joint construction. Apply current that produces a 75 deg C rise above ambient at the joint. Run 500 cycles at 3 h ON / 1 h OFF. At cycle 24, readjust current to maintain the 75 deg C rise.",
       "Pass if temperature rise at the joint during the 500th cycle <= 15 deg C above the rise at the 25th cycle; no separation, insulator cracking, or permanent deformation. Fail temperature creep > 15 deg C between cycle 25 and cycle 500, or any mechanical/insulation failure.",
       "Bus-bar inspection record, current-density worksheet, 500-cycle joint log."),
    ul("UL 1778", "U-25", "Production-line dielectric & grounding tests", "Annex PPP", "All produced units", "Standard",
       "On every produced unit: PPP.1 Dielectric - apply 40-70 Hz AC (or DC equivalent) between primary wiring (and connected components) and (a) accessible dead metal likely to become energized and (b) accessible low-voltage parts (<= 42.4 V peak / 60 V DC). Use Condition A (1 minute) or Condition B (1 second at the per-Table-PPP.1 elevated voltage). Test equipment must indicate voltage and trigger audible/visual breakdown alarm. PPP.2 Grounding continuity - verify continuity between the protective earth pin and accessible metal.",
       "Pass if every production unit withstands the dielectric without breakdown AND grounding continuity is present on every unit and recorded. Fail any unit that fails either test; that unit is held and corrected before shipment.",
       "Per-unit hi-pot/ground continuity record, hold/disposition log for failures."),
]


TEST_EQUIPMENT_ITEMS: List[TestEquipmentItem] = [
   TestEquipmentItem("TE-001", "Programmable AC source / ship power simulator", "UPS-24765-007; UPS-1399-001 through UPS-1399-007", "Voltage, frequency, transient, interruption capability", "Record source program/version used for each run."),
   TestEquipmentItem("TE-002", "Load bank / electronic load", "UPS-24765-013 through UPS-24765-026; UPS-INT-003 through UPS-INT-021", "0 to 250 percent configured load as applicable", "Include AC/DC mode, phase, PF, and cooling setup."),
   TestEquipmentItem("TE-003", "Power analyzer", "UPS-24765-009; UPS-24765-013 through UPS-24765-024; UPS-1399-008 through UPS-1399-015; UPS-INT-002 through UPS-INT-016", "Voltage, current, power, PF, harmonics", "Record channel wiring and integration interval."),
   TestEquipmentItem("TE-004", "Oscilloscope and differential probes", "UPS-24765-007; UPS-24765-008; UPS-24765-015; UPS-24765-026; UPS-1399-002 through UPS-1399-004; UPS-INT-018; UPS-INT-019", "Bandwidth/sample rate suitable for transient capture", "Record probe attenuation, sample rate, and trigger settings."),
   TestEquipmentItem("TE-005", "Voltage spike generator", "UPS-24765-008; UPS-1399-003", "1.0 kVp or 2.5 kVp as configured", "Attach calibration/setup sheet and input-terminal capture."),
   TestEquipmentItem("TE-006", "Megohmmeter / insulation tester", "UPS-24765-004; UPS-1399-012", "150 VDC / 500 VDC and resistance range", "Record dwell time and conductor-to-ground points."),
   TestEquipmentItem("TE-007", "Dielectric withstand tester", "UPS-24765-005", "Configured dielectric voltage and leakage range", "Record ramp, dwell, trip setting, and battery isolation state."),
   TestEquipmentItem("TE-008", "Leakage / ground current meter", "UPS-24765-028; UPS-1399-010; UPS-1399-011", "mA leakage and HBI current range", "Record fixture and frequency band used."),
   TestEquipmentItem("TE-009", "Calibrated DMM / meter set", "Inspection Checklist; UPS-INT-001 through UPS-INT-013; UPS-INT-023", "Voltage, resistance, continuity, current as applicable", "Use for spot checks and telemetry comparisons."),
   TestEquipmentItem("TE-010", "Current probe / shunt", "UPS-24765-009; UPS-24765-025; UPS-1399-008; UPS-1399-015; UPS-INT-004; UPS-INT-007; UPS-INT-011", "AC/DC current and pulse response", "Record probe ratio, shunt value, and burden rating."),
   TestEquipmentItem("TE-011", "Thermal chamber", "UPS-24765-034; UPS-24765-036; UPS-INT-020; UPS-INT-021", "Temperature/humidity profile capability", "For MIL-STD-810 lab work, attach the lab report instead of duplicating profile details."),
   TestEquipmentItem("TE-012", "Thermocouples / RTDs / data logger", "UPS-24765-034; UPS-INT-013; UPS-INT-020; UPS-INT-021; UPS-INT-023", "Temperature accuracy and channel count", "Record sensor location map and logger file."),
   TestEquipmentItem("TE-013", "Scale and dimensional tools", "UPS-24765-002; INS-SIZE-001 through INS-SIZE-006", "Weight, width, depth, height, CoG", "Record scale ID, caliper/tape ID, and tare method."),
   TestEquipmentItem("TE-014", "Sound level meter", "UPS-24765-031", "dB range and weighting per procedure", "Record background correction and microphone location."),
   TestEquipmentItem("TE-015", "Battery cycler / charger analyzer", "UPS-24765-023; UPS-24765-027; UPS-LI-003 through UPS-LI-011; UPS-INT-010 through UPS-INT-017", "Charge/discharge current, voltage, capacity", "Record charge protocol, current limits, and safety interlocks."),
   TestEquipmentItem("TE-016", "Lithium abuse-test fixture and safety instrumentation", "UPS-LI-004 through UPS-LI-011", "Short resistance, pressure, temperature, current, video", "May be provided by qualified lab; attach lab equipment list/report."),
   TestEquipmentItem("TE-017", "Communication interface tools", "UPS-24765-037; UPS-INT-001; UPS-INT-022 through UPS-INT-025; SNMP-001 through SNMP-009", "Serial/debug, SNMP OID walk/get/set/trap receiver, BMS, relay/discrete tools", "For SNMP rows, record numeric OID addresses, SNMP card firmware, version/security settings, trap destination, and tool version; do not use serial command names as SNMP acceptance evidence."),
   TestEquipmentItem("TE-018", "Lab qualification reports", "UPS-24765-029; UPS-24765-030; UPS-24765-033; UPS-24765-036", "MIL-DTL-901, MIL-STD-167-1, MIL-STD-461, MIL-STD-810", "Use for outsourced lab tests where detailed equipment remains in the lab report."),
]


INSPECTION_ITEMS: List[InspectionItem] = [
    InspectionItem("Mechanical/construction", "INS-MECH-001", "UPS-24765-001", "Cable bend radius", "Req 3.3; Method 4.5", tf(L("Inspect all power/control harness bends at entry, routing changes, and terminations; measure cable OD and bend radius.")), tf(L("PASS if bend radius >="), F("cable_bend_radius_multiplier", "0"), L(" x cable OD with no insulation stress or sharp edge contact.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-002", "UPS-24765-001", "Pass-through protection", "Req 3.3; Method 4.5", tf(L("Inspect every wire/cable pass-through, bulkhead, and panel hole for grommet/bushing/edge protection.")), tf(L("PASS if every pass-through is grommeted or otherwise protected and no conductor contacts an unfinished edge.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-003", "UPS-24765-001", "Bolted connections torque-marked", "Req 3.3; Method 4.5", tf(L("Inspect power terminals, ground bonds, bus bars, battery links, and structural fasteners for torque marks and torque record traceability.")), tf(L("PASS if all required bolted connections have torque witness marks and torque record entries; fail missing or disturbed marks.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-004", "UPS-24765-001", "Ground stud and conductor", "Req 3.3; Method 4.5", tf(L("Inspect chassis ground stud, marking, hardware stack, and conductor size.")), tf(L("PASS if ground stud accepts >= #6 AWG equivalent conductor or approved drawing requirement and is clearly bonded/marked.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-005", "UPS-24765-001", "Emergency power off present", "Req 3.3; Method 4.5", tf(L("Verify EPO/remote off feature presence, labeling, guarded/intentional action, and wiring to control circuit.")), tf(L("PASS if EPO is present where required, labeled, mechanically protected against accidental operation, and functionally checked.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-006", "UPS-24765-001", "Nameplate completeness", "Req 3.3; Method 4.5", tf(L("Inspect main nameplate for part number, serial number, voltage, current/power, frequency, weight, date or date code, and manufacturer.")), tf(L("PASS if all required nameplate fields are legible, durable, and match configuration inputs/drawings.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-007", "UPS-24765-001", "Warning placards", "Req 3.3; Method 4.5", tf(L("Inspect shock, stored energy, battery, lithium, EPO, service, weight/lift, and hot-surface placards where applicable.")), tf(L("PASS if required placards are present, legible, durable, and located at the hazard/control point.")), [M24765, NAVSEA]),
    InspectionItem("Mechanical/construction", "INS-MECH-008", "UPS-24765-001", "Conformal coat on listed PCBAs", "Req 3.3; Method 4.5", tf(L("Inspect PCBAs listed for conformal coating against drawing/BOM and coating workmanship criteria.")), tf(L("PASS if required PCBAs are coated, cured, masked correctly, and free of unapproved voids/bridges.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-009", "UPS-24765-001", "Fan rotation marked", "Req 3.3; Method 4.5", tf(L("Inspect fan airflow arrows, rotation marking, connector keying, and airflow path.")), tf(L("PASS if airflow direction is marked and agrees with installed fan orientation and thermal design.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-010", "UPS-24765-001", "Fastener captiveness", "Req 3.3; Method 4.5", tf(L("Inspect service panels, covers, and removable assemblies for captive hardware where required by drawing/service plan.")), tf(L("PASS if required fasteners are captive/retained and cannot be lost into energized compartments during normal service.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-011", "UPS-24765-001", "Wire-tie spacing", "Req 3.3; Method 4.5", tf(L("Measure harness support spacing along unsupported runs and near terminations.")), tf(L("PASS if wire-tie/support spacing <="), F("wire_tie_spacing_limit_in", "0"), L(" in unless drawing specifies a stricter or approved alternate support.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-012", "UPS-24765-001", "Abrasion protection", "Req 3.3; Method 4.5", tf(L("Inspect harnesses near sheet metal, heatsinks, transformers, fans, and moving/removable covers for chafe protection.")), tf(L("PASS if abrasion sleeves/stand-offs/ties prevent contact damage over full service motion range.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-013", "UPS-24765-001", "Service access clearance", "Req 3.3; Method 4.5", tf(L("Verify access to fuses, disconnects, terminals, fans, filters, batteries, and field wiring without unapproved disassembly.")), tf(L("PASS if service access matches drawing/manual and no hazardous live parts are exposed without required tool/cover logic.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-014", "UPS-24765-001", "Connector locking", "Req 3.3; Method 4.5", tf(L("Inspect every plug-in connector for latch, lockwire, screw lock, retention clip, or approved retention method.")), tf(L("PASS if each connector retention method is present and engaged with no partially seated connector.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-015", "UPS-24765-001", "Terminal covers", "Req 3.3; Method 4.5", tf(L("Inspect AC, DC bus, battery, charger, and high-energy terminals for covers/barriers.")), tf(L("PASS if no hazardous terminal is reachable without tool removal of a protective cover/barrier.")), [M24765, NAVSEA]),
    InspectionItem("Mechanical/construction", "INS-MECH-016", "UPS-24765-001", "Protective bonding continuity", "Req 3.3; Method 4.5", tf(L("Verify bond straps/jumpers across removable panels, doors, filters, and grounded subassemblies.")), tf(L("PASS if required bonds are installed, marked, and electrically continuous per drawing/test record.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-017", "UPS-24765-001", "Foreign object/debris cleanout", "Req 3.3; Method 4.5", tf(L("Inspect enclosure, PCBAs, fan trays, battery bay, and cable troughs for FOD after assembly.")), tf(L("PASS if no loose hardware, wire clippings, solder debris, packing material, or conductive contamination remains.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-018", "UPS-24765-001", "Cooling path unobstructed", "Req 3.3; Method 4.5", tf(L("Inspect intake/exhaust path, filters, fan guards, cable routing, and required clearances.")), tf(L("PASS if airflow path is unobstructed and serviceable filters/guards are installed in correct orientation.")), [M24765]),
    InspectionItem("Mechanical/construction", "INS-MECH-019", "UPS-24765-001", "Cable separation", "Req 3.3; Method 4.5", tf(L("Inspect separation between power, signal, battery, safety, and communication harnesses against drawing/EMI rules.")), tf(L("PASS if required physical separation, shielding, twist, and routing constraints are met.")), [M24765, M461]),
    InspectionItem("Mechanical/construction", "INS-MECH-020", "UPS-24765-001", "Workmanship final inspection", "Req 3.3; Method 4.5", tf(L("Perform final visual workmanship inspection for solder, crimp, strain relief, labeling, corrosion protection, paint/coating, and assembly damage.")), tf(L("PASS if all workmanship criteria are met and no open defect remains before powered test.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-021", "UPS-24765-001", "AC input terminal labeling", "Req 3.3; Method 4.5", tf(L("Inspect AC input terminal labels, phase/line identification, protective covers, and drawing match.")), tf(L("PASS if labels are legible, durable, correct for voltage/frequency/phase, and match wiring drawings.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-022", "UPS-24765-001", "Output terminal labeling", "Req 3.3; Method 4.5", tf(L("Inspect AC/DC output terminal labels, polarity/phase marking, load rating, and protective covers.")), tf(L("PASS if output terminals are correctly labeled, protected, and match configured outputs.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-023", "UPS-24765-001", "Fuse and breaker ratings installed", "Req 3.3; Method 4.5", tf(L("Compare installed fuses, breakers, and protectors against BOM/drawing rating, interrupt rating, and curve/type.")), tf(L("PASS if each protective device rating and type matches approved BOM/drawing and is accessible/marked as required.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-024", "UPS-24765-001", "Battery cable polarity marking", "Req 3.3; Method 4.5", tf(L("Inspect battery positive/negative cable color, labels, keying, and polarity markings at both ends.")), tf(L("PASS if polarity is unambiguous, durable, and matches schematic/BMS/charger connections.")), [M24765, NAVSEA]),
      InspectionItem("Mechanical/construction", "INS-MECH-025", "UPS-24765-001", "Lug insulation and crimp support", "Req 3.3; Method 4.5", tf(L("Inspect crimp lugs for insulation sleeves/boots, strain relief, crimp witness, and conductor support.")), tf(L("PASS if lugs are insulated/protected as required, strain relieved, and show approved crimp evidence.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-026", "UPS-24765-001", "External cable strain relief", "Req 3.3; Method 4.5", tf(L("Inspect external cables and field wiring entries for clamps, glands, backshells, and pull-relief.")), tf(L("PASS if each external cable has approved strain relief and cannot transfer pull load to terminals/conductors.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-027", "UPS-24765-001", "Sharp edge deburring", "Req 3.3; Method 4.5", tf(L("Inspect sheet-metal edges, cutouts, brackets, and harness routing surfaces for burrs/sharp edges.")), tf(L("PASS if all accessible/routing edges are deburred, coated, or protected so wiring/service personnel are not cut or abraded.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-028", "UPS-24765-001", "Lifting and handling markings", "Req 3.3; Method 4.5", tf(L("Inspect lifting points, handles, rack-slide warnings, center-of-gravity markings, and handling labels.")), tf(L("PASS if required lift/handling markings are present, legible, and consistent with measured weight/CoG.")), [M24765]),
      InspectionItem("Mechanical/construction", "INS-MECH-029", "UPS-24765-001", "Mounting and rack hardware", "Req 3.3; Method 4.5", tf(L("Inspect mounting feet, rack rails, captive nuts, shock/vibration hardware, and required installation kit contents.")), tf(L("PASS if mounting hardware is complete, correct, retained, and matches installation drawing/qualification configuration.")), [M24765, M167, M901]),
      InspectionItem("Mechanical/construction", "INS-MECH-030", "UPS-24765-001", "Corrosion protection and finish", "Req 3.3; Method 4.5", tf(L("Inspect coating, plating, sealant, exposed metal, fastener finish, and dissimilar-metal isolation.")), tf(L("PASS if corrosion protection is complete with no exposed base metal or unapproved dissimilar-metal contact.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-001", "UPS-24765-002", "UPS width", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed width including protrusions required for operation/installation.")), tf(L("PASS if measured width is <= max_width_in from Configuration Inputs and the source drawing/PDC reference is recorded.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-002", "UPS-24765-002", "UPS depth", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed depth including connectors, handles, strain reliefs, and required guards.")), tf(L("PASS if measured depth is <= max_depth_in from Configuration Inputs and the source drawing/PDC reference is recorded.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-003", "UPS-24765-002", "UPS height", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed height including feet, rails, covers, and lift features.")), tf(L("PASS if measured height is <= max_height_in from Configuration Inputs and the source drawing/PDC reference is recorded.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-004", "UPS-24765-002", "UPS-only weight", "Req 3.3.3.1; Method 4.6.1", tf(L("Weigh UPS without external battery module using calibrated scale; record scale ID and tare method.")), tf(L("PASS if UPS-only weight is <= max_ups_only_weight_lb from Configuration Inputs and the calibrated scale ID is recorded.")), [M24765]),
   InspectionItem("Size/weight", "INS-SIZE-005", "UPS-24765-002", "UPS+battery weight", "Req 3.3.3.1; Method 4.6.1", tf(L("Weigh UPS plus required battery module/string using calibrated scale.")), tf(L("PASS if combined weight is <= max_ups_battery_weight_lb from Configuration Inputs and the calibrated scale ID is recorded.")), [M24765]),
   InspectionItem("Size/weight", "INS-SIZE-006", "UPS-24765-002", "Center of gravity", "Req 3.3.3.1; Method 4.6.1", tf(L("Determine CoG using approved weighing/fixture method for transport/install configuration and record cog_reference_origin.")), tf(L("PASS if CoG X/Y/Z are within cog_x_min/max_in, cog_y_min/max_in, and cog_z_min/max_in from Configuration Inputs and lift/install markings reflect measured CoG where required.")), [M24765]),
    InspectionItem("Enclosure", "INS-ENCL-001", "UPS-24765-006", "Drip test", "Req 3.2.10.1; Method 4.6.5", tf(L("Run drip-proof exposure for 1 hr at 45 deg per method, with unit configured as installed.")), tf(L("PASS if no water ingress reaches energized/safety-critical areas and post-test function/inspection is acceptable.")), [M24765]),
    InspectionItem("Enclosure", "INS-ENCL-002", "UPS-24765-006", "Gasket compression", "Req 3.3.3.3; Method 4.6.5", tf(L("Inspect gasket contact, compression set, seam overlap, fastener compression, and discontinuities.")), tf(L("PASS if gasket compression is continuous and matches drawing without gaps, cuts, twist, or over-compression.")), [M24765]),
    InspectionItem("Enclosure", "INS-ENCL-003", "UPS-24765-006", "Drain path", "Req 3.3.3.3; Method 4.6.5", tf(L("Inspect drain/weep paths and cable entries after drip exposure.")), tf(L("PASS if water drains away from electronics/battery terminals and no blocked drain path remains.")), [M24765]),
    InspectionItem("Enclosure", "INS-ENCL-004", "UPS-24765-006", "Battery internal/external configuration", "Req 3.2.10.1; Method 4.6.5", tf(L("Verify battery internal/external placement against configured kVA/design and drawing.")), tf(L("PASS if battery location matches approved configuration and all interconnects/protection are installed.")), [M24765]),
    InspectionItem("Enclosure", "INS-ENCL-005", "UPS-24765-006", "Door/panel retention", "Req 3.3.3.3; Method 4.6.5", tf(L("Inspect doors, lids, covers, latches, hinges, and panel hardware after drip/incline handling.")), tf(L("PASS if panels remain secure, aligned, gasketed, and serviceable with no hardware loosening.")), [M24765]),
    InspectionItem("Lithium safeguards", "INS-LI-001", "UPS-LI-002", "Pack-level OCP fuse rating recorded", "Sections 1.4.1-1.4.5", tf(L("Record pack-level fuse/breaker/device part number, rating, interrupt rating, and location.")), tf(L("PASS if OCP rating is documented, approved for pack fault energy, and installed in the required location.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-002", "UPS-LI-002", "Per-string fusing", "Sections 1.4.1-1.4.5", tf(L("Inspect each parallel string for independent fuse/OCP device and traceability.")), tf(L("PASS if each string has approved independent protection or approved design rationale.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-003", "UPS-LI-002", "Vent area and direction", "Sections 1.4.1-1.4.5", tf(L("Inspect pack and enclosure vent area, flow path, obstructions, and direction relative to personnel/equipment.")), tf(L("PASS if venting path is unobstructed and directed per safety design with no blocked vent area.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-004", "UPS-LI-002", "BMS part number and firmware", "Sections 1.4.1-1.4.5", tf(L("Record BMS part number, serial/version, firmware, and checksum/configuration ID where available.")), tf(L("PASS if BMS P/N and firmware match approved safety data package.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-005", "UPS-LI-002", "Cell balancing active", "Sections 1.4.1-1.4.5", tf(L("Verify balancing hardware/firmware presence and demonstrate active/passive balancing status through BMS data or approved test.")), tf(L("PASS if balancing is present/active as approved or safety review documents why not required.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-006", "UPS-LI-002", "No chemistry mixing", "Sections 1.4.1-1.4.5", tf(L("Inspect cells/modules for manufacturer, model, chemistry, capacity, voltage, and lot/date compatibility.")), tf(L("PASS if no dissimilar cell chemistries, capacities, or unapproved lots are mixed in the same pack/string.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-007", "UPS-LI-002", "Independent OV and OT cutoff", "Sections 1.4.1-1.4.5", tf(L("Verify over-voltage and over-temperature cutoff paths, independence from normal control where required, and trip thresholds from approved design.")), tf(L("PASS if independent OV and OT cutoff functions are present, documented, and pass functional/bench verification.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-008", "UPS-LI-002", "Charger-fault lockout", "Sections 1.4.1-1.4.5", tf(L("Simulate or review approved safe test of charger fault and battery reuse/recharge lockout.")), tf(L("PASS if failed charging-system behavior prevents unsafe recharge/reuse until approved service action.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-009", "UPS-LI-002", "Lithium warning labels", "Sections 1.4.1-1.4.5", tf(L("Inspect lithium handling, charging, service, shipping, and hazard labels at pack/enclosure/service points.")), tf(L("PASS if labels are present, durable, legible, and match safety data package language/location.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-010", "UPS-LI-002", "Cell insulation barriers", "Sections 1.4.1-1.4.5", tf(L("Inspect barriers between cells/modules/bus bars and grounded or conductive structures.")), tf(L("PASS if required barriers are installed, undamaged, retained, and provide approved creepage/clearance/isolation.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-011", "UPS-LI-002", "Bus-bar torque witness marks", "Sections 1.4.1-1.4.5", tf(L("Inspect lithium bus-bar and terminal fasteners for torque record and witness marks.")), tf(L("PASS if every bus-bar/terminal fastener has approved torque record and intact witness mark.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-012", "UPS-LI-002", "Lockable service disconnect", "Sections 1.4.1-1.4.5", tf(L("Inspect battery service disconnect, lockout capability, labeling, and open/closed indication.")), tf(L("PASS if disconnect is accessible to authorized service, lockable/taggable, labeled, and electrically functional.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-013", "UPS-LI-002", "No exposed terminals reachable without tool", "Sections 1.4.1-1.4.5", tf(L("Inspect pack/enclosure for exposed energized terminals using normal service access states.")), tf(L("PASS if hazardous terminals are not reachable without tool removal of protective covers/barriers.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-014", "UPS-LI-002", "BMS protocol matches spec", "Sections 1.4.1-1.4.5", tf(L("Verify BMS communication protocol, baud/addressing, message map, and required data fields against approved ICD/spec.")), tf(L("PASS if protocol, scaling, timing, and required messages match the approved package.")), [NAVSEA]),
    InspectionItem("Lithium safeguards", "INS-LI-015", "UPS-LI-002", "Cell/module retention", "Sections 1.4.1-1.4.5", tf(L("Inspect cell/module restraints, compression hardware where used, shock/vibration retention, and isolation from enclosure.")), tf(L("PASS if all cells/modules are mechanically retained per drawing with no movement/chafe risk.")), [NAVSEA, M167, M901]),
    InspectionItem("Lithium safeguards", "INS-LI-016", "UPS-LI-002", "Thermal sensor placement", "Sections 1.4.1-1.4.5", tf(L("Verify thermistor/RTD locations on cells/modules, charger, and pack hot spots against approved thermal design.")), tf(L("PASS if required sensors are present, bonded/retained, wired, and mapped to BMS channels correctly.")), [NAVSEA]),
]


def so(group: str, oid: str, name: str, cmd: str, variable: str, status: str, trap: str, notes: str = "") -> SnmpOid:
    return SnmpOid(group, oid, name, cmd, variable, status, trap, notes)


SNMP_OIDS: List[SnmpOid] = [
    # upsIdent Group (1.3.6.1.2.1.33.1.1)
    so("upsIdent", "1.3.6.1.2.1.33.1.1.1", "upsIdentManufacturer", "MAN", "upsData->man", "Implemented", "N/A", "Returns manufacturer string. Compare to nameplate."),
    so("upsIdent", "1.3.6.1.2.1.33.1.1.2", "upsIdentModel", "MOD", "upsData->model", "Implemented", "N/A", "Returns model string. Compare to nameplate."),
    so("upsIdent", "1.3.6.1.2.1.33.1.1.3", "upsIdentAgentSoftwareVersion", "VER", "upsData->verSoftware", "Implemented", "N/A", "Compare to UPS firmware version."),
    so("upsIdent", "1.3.6.1.2.1.33.1.1.4", "upsIdentName", "UID", "parseType->snmpUid", "Implemented (hardcoded 1)", "N/A", "Returns hardcoded UID=1 unless UID set command was issued."),
    so("upsIdent", "1.3.6.1.2.1.33.1.1.5", "upsIdentAttachedDevices", "—", "—", "Not implemented", "N/A", "Expect noSuchObject/noSuchName response."),
    # upsBattery Group (1.3.6.1.2.1.33.1.2)
    so("upsBattery", "1.3.6.1.2.1.33.1.2.1", "upsBatteryStatus", "ST1", "upsData->batCond", "Implemented", "N/A", "Enum: 1=unknown 2=normal 3=low 4=depleted."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.2", "upsSecondsOnBattery", "ST1", "upsData->secOnBat", "Implemented", "N/A", "Zero on utility; counts up on battery."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.3", "upsEstimatedMinutesRemaining", "ST1", "upsData->estSecBat/60", "Implemented", "N/A", "Predicted runtime in minutes."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.4", "upsEstimatedChargeRemaining", "ST1", "upsData->batChgPct", "Implemented", "N/A", "Reported as integer percent."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.5", "upsBatteryVoltage", "ST1", "upsData->voltBat * 10", "Implemented", "N/A", "Scaling x10; divide by 10 for V."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.6", "upsBatteryCurrent", "ST1", "upsData->ampBat * 10 (on bat) / upsData->ampChg * 10 (on util)", "Implemented", "N/A", "Source variable swaps between bat current (discharge) and chg current (charge). Sign convention per RFC."),
    so("upsBattery", "1.3.6.1.2.1.33.1.2.7", "upsBatteryTemperature", "ST1", "upsData->tAmb", "Implemented", "N/A", "Reports ambient (tAmb), not cell temperature."),
    # upsInput Group (1.3.6.1.2.1.33.1.3)
    so("upsInput", "1.3.6.1.2.1.33.1.3.1", "upsInputLineBads", "—", "—", "Not implemented", "N/A", "Expect noSuchObject."),
    so("upsInput", "1.3.6.1.2.1.33.1.3.2", "upsInputNumLines", "ST2", "Hardcoded 1", "Implemented (hardcoded)", "N/A", "Always returns 1."),
    so("upsInput", "1.3.6.1.2.1.33.1.3.3.1.2", "upsInputFrequency", "ST2", "upsData->freqIn * 10", "Implemented", "N/A", "Scaling x10; divide by 10 for Hz."),
    so("upsInput", "1.3.6.1.2.1.33.1.3.3.1.3", "upsInputVoltage", "ST2", "upsData->voltIn * 10", "Implemented", "N/A", "Scaling x10; divide by 10 for V."),
    so("upsInput", "1.3.6.1.2.1.33.1.3.3.1.4", "upsInputCurrent", "—", "—", "Not implemented", "N/A", "Firmware lacks input ADC trace; expect noSuchObject."),
    so("upsInput", "1.3.6.1.2.1.33.1.3.3.1.5", "upsInputTruePower", "—", "—", "Not implemented", "N/A", "Expect noSuchObject."),
    # upsOutput Group (1.3.6.1.2.1.33.1.4)
    so("upsOutput", "1.3.6.1.2.1.33.1.4.1", "upsOutputSource", "ST3", "upsBoss.upsState/bypassMode", "Implemented", "N/A", "Enum: 0=other 1=battery 2=bypass 3=normal 4=booster 5=reducer."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.2", "upsOutputFrequency", "ST3", "upsData->freqOut * 10", "Implemented", "N/A", "Scaling x10."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.3", "upsOutputNumLines", "ST3", "Hardcoded 1", "Implemented (hardcoded)", "N/A", "Always returns 1."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.4.1.2", "upsOutputVoltage", "ST3", "upsData->voltOut * 10 (voltIn if bypass)", "Implemented", "N/A", "Swap to input voltage during bypass."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.4.1.3", "upsOutputCurrent", "ST3", "upsData->ampOut * 10", "Implemented", "N/A", "Scaling x10."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.4.1.4", "upsOutputPower", "ST3", "upsData->powOut", "Implemented", "N/A", "Reported in watts."),
    so("upsOutput", "1.3.6.1.2.1.33.1.4.4.1.5", "upsOutputPercentLoad", "ST3", "upsData->loadPctOut", "Implemented", "N/A", "Reported as integer percent."),
    # upsBypass Group (1.3.6.1.2.1.33.1.5)
    so("upsBypass", "1.3.6.1.2.1.33.1.5.1", "upsBypassFrequency", "ST4", "upsData->freqIn * 10 (if bypass)", "Implemented (bypass-gated)", "N/A", "Zero when not in bypass."),
    so("upsBypass", "1.3.6.1.2.1.33.1.5.2", "upsBypassNumLines", "ST4", "1 if bypass else 0", "Implemented (bypass-gated)", "N/A", "Zero when not in bypass."),
    so("upsBypass", "1.3.6.1.2.1.33.1.5.3.1.2", "upsBypassVoltage", "ST4", "upsData->voltIn * 10 (if bypass)", "Implemented (bypass-gated)", "N/A", "Zero when not in bypass."),
    so("upsBypass", "1.3.6.1.2.1.33.1.5.3.1.3", "upsBypassCurrent", "ST4", "Hardcoded 0", "Stub (always 0)", "N/A", "Firmware never measures bypass current."),
    so("upsBypass", "1.3.6.1.2.1.33.1.5.3.1.4", "upsBypassPower", "ST4", "Hardcoded 0", "Stub (always 0)", "N/A", "Firmware never measures bypass power."),
    # upsAlarm Group (1.3.6.1.2.1.33.1.6)
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.1", "upsAlarmBatteryBad", "—", "—", "Not implemented", "No", "Absent from ST5; not observable by SNMP card."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.2", "upsAlarmOnBattery", "ST5 Bit 2", "upsData->dcMode == AUTO_ON or MANUAL_ON", "Implemented", "Yes", "Trap-capable. Same dcMode source as 1.6.3.6."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.3", "upsAlarmLowBattery", "—", "—", "Not implemented (state-machine internal)", "No", "Handled by DSP state machine; not on ST5."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.4", "upsAlarmDepletedBattery", "—", "—", "Not implemented", "No", "Absent from ST5."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.5", "upsAlarmTempBad", "ST5 Bit 1", "upsBoss.tSink2 > TEMP_HS_ALM_ON or TEMP_HS_TRIP_ON", "Implemented", "Yes", "Trap-capable. Heatsink-based, not cell temp."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.6", "upsAlarmInputBad", "ST5 Bit 2", "upsData->dcMode", "Implemented", "Yes", "Trap-capable. Shares Bit 2 with upsAlarmOnBattery."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.7", "upsAlarmOutputBad", "ST5 Bit 3", "upsData->invFaultAlm == ON_ALARM", "Implemented", "Yes", "Trap-capable. Asserts on inverter fault."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.8", "upsAlarmOutputOverload", "ST5 Bit 4", "upsData->loadPctOut >= 105.0", "Implemented", "Yes", "Trap-capable. Threshold 105% rated load."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.9", "upsAlarmOnBypass", "ST5 Bit 5", "Hardcoded 0", "Empty field (always 0)", "No", "Bit 5 never set; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.10", "upsAlarmBypassBad", "ST5 Bit 5", "Hardcoded 0", "Empty field (always 0)", "No", "Shares Bit 5 zero; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.11", "upsAlarmOutputOffAsRequested", "ST5 Bit 6", "upsData->invMode == AUTO_OFF or MANUAL_OFF", "Implemented", "Yes", "Trap-capable. Asserts on commanded inverter off."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.12", "upsAlarmUpsOffAsRequested", "ST5 Bit 7", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.13", "upsAlarmChargerFailed", "ST5 Bit 8", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.14", "upsAlarmUpsOutputOff", "ST5 Bit 9", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.15", "upsAlarmUpsSystemOff", "—", "—", "Not implemented", "No", "Absent from ST5."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.16", "upsAlarmFanFailure", "ST5 Bit 10", "upsData->fanFail == TRUE", "Implemented", "Yes", "Trap-capable."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.17", "upsAlarmFuseFailure", "ST5 Bit 11", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.18", "upsAlarmGeneralFault", "ST5 Bit 12", "!externalDioInput(2) (FA10362 only)", "FA10362 build only", "FA10362 only", "Door-sensor driven. Other builds: empty."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.19", "upsAlarmDiagnosticTestFailed", "—", "—", "Not implemented", "No", "Absent from ST5."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.20", "upsAlarmCommunicationsLost", "—", "—", "Not implemented", "No", "Absent from ST5."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.21", "upsAlarmAwaitingPower", "ST5 Bit 13", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.22", "upsAlarmShutdownPending", "ST5 Bit 14", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.23", "upsAlarmShutdownImminent", "ST5 Bit 15", "Empty field", "Empty field (never set)", "No", "ST5 bit reserved but never driven; cannot trap."),
    so("upsAlarm", "1.3.6.1.2.1.33.1.6.3.24", "upsAlarmTestInProgress", "—", "—", "Not implemented", "No", "Absent from ST5."),
    # upsTraps Group (1.3.6.1.2.1.33.2)
    so("upsTraps", "1.3.6.1.2.1.33.2.0.1", "upsTrapOnBattery", "ST5 Bit 2 transition", "NetAgent card detects 0->1 on Bit 2", "Implemented", "Yes", "Notification PDU. Varbinds: upsBatteryStatus, upsSecondsOnBattery."),
    so("upsTraps", "1.3.6.1.2.1.33.2.0.2", "upsTrapTestCompleted", "—", "—", "Not implemented", "No", "STR returns hardcoded 1; no test lifecycle; trap cannot fire."),
    so("upsTraps", "1.3.6.1.2.1.33.2.0.3", "upsTrapAlarmEntryAdded", "Any active ST5 bit 0->1", "NetAgent emits on alarm onset", "Implemented (7 alarms)", "Yes", "Fires for Bits 1, 2, 3, 4, 6, 10; Bit 12 only in FA10362 build."),
    so("upsTraps", "1.3.6.1.2.1.33.2.0.4", "upsTrapAlarmEntryRemoved", "Any active ST5 bit 1->0", "NetAgent emits on alarm clear", "Implemented (7 alarms)", "Yes", "Fires on clearing of the same 7 active alarms."),
    # upsTest Group (1.3.6.1.2.1.33.1.7)
    so("upsTest", "1.3.6.1.2.1.33.1.7.1", "upsTestId", "—", "—", "Not implemented", "N/A", "Test lifecycle not supported."),
    so("upsTest", "1.3.6.1.2.1.33.1.7.2", "upsTestSpinLock", "—", "—", "Not implemented", "N/A", "Test lifecycle not supported."),
    so("upsTest", "1.3.6.1.2.1.33.1.7.3", "upsTestResultsSummary", "STR", "Hardcoded 1 (passed)", "Stub (always 1)", "N/A", "Always returns passed; no real test runs."),
    so("upsTest", "1.3.6.1.2.1.33.1.7.4", "upsTestResultsDetail", "STR", "Stub", "Stub (no data)", "N/A", "Returns stub value."),
    so("upsTest", "1.3.6.1.2.1.33.1.7.5", "upsTestStartTime", "—", "—", "Not implemented", "N/A", "Test lifecycle not supported."),
    so("upsTest", "1.3.6.1.2.1.33.1.7.6", "upsTestElapsedTime", "—", "—", "Not implemented", "N/A", "Test lifecycle not supported."),
    # upsControl Group (1.3.6.1.2.1.33.1.8)
    so("upsControl", "1.3.6.1.2.1.33.1.8.1", "upsShutdownType", "SDA", "upsData->shutdownType (1 or 2)", "Implemented (poll/set)", "N/A", "Writable from UPS_ON_BAT, UPS_ON_UTIL, or UPS_EXT_DC_ON state."),
    so("upsControl", "1.3.6.1.2.1.33.1.8.2", "upsShutdownAfterDelay", "PSD", "upsData->secShutdownDelay", "Implemented (poll/set)", "N/A", "Set arms countdown; state controller transitions to UPS_OFF."),
    so("upsControl", "1.3.6.1.2.1.33.1.8.3", "upsStartupAfterDelay", "STD", "upsData->secStartupDelay, delayedStartup", "Implemented (poll/set)", "N/A", "Set arms delayed start from UPS_OFF/restart path."),
    so("upsControl", "1.3.6.1.2.1.33.1.8.4", "upsRebootWithDuration", "RWD", "setSnmpReboot(temp1 * 1000)", "Implemented (poll/set)", "N/A", "Set forces UPS_OFF; reboot flag clears after timer."),
    so("upsControl", "1.3.6.1.2.1.33.1.8.5", "upsAutoRestart", "ATR", "app_settings_autostart_enabled()", "Implemented (poll-only)", "N/A", "snmp.h labels Poll+Set but handler is read-only."),
    # upsConfig Group (1.3.6.1.2.1.33.1.9)
    so("upsConfig", "1.3.6.1.2.1.33.1.9.1", "upsConfigInputVoltage", "NOM", "upsBoss.voltInNom (or UPSVOLTINNOMHI / UPS_VOLTINNOM under WRPFC)", "Implemented", "N/A", "Compare to PDC nominal input voltage."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.2", "upsConfigInputFreq", "NOM", "upsBoss.freqInNom * 10", "Implemented", "N/A", "Scaling x10."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.3", "upsConfigOutputVoltage", "NOM", "upsBoss.voltOutNom", "Implemented", "N/A", "Compare to PDC nominal output voltage."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.4", "upsConfigOutputFreq", "NOM", "upsBoss.freqOutNom * 10", "Implemented", "N/A", "Scaling x10."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.5", "upsConfigOutputVA", "NOM", "upsBoss.vaOutNom", "Implemented", "N/A", "Compare to rated VA."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.6", "upsConfigOutputPower", "NOM", "upsBoss.powOutNom", "Implemented", "N/A", "Compare to rated W."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.7", "upsConfigLowBattTime", "NOM", "Hardcoded NOM trailing fields 1,2,100,140", "Implemented (hardcoded)", "N/A", "Fixed value; not configurable."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.8", "upsConfigAudibleStatus", "NOM (set)", "upsBoss.battleshort (FA00007 build)", "FA00007 build only", "N/A", "Set-path repurposed to toggle battleshort via audible enable/disable positions."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.9", "upsConfigLowVoltageTransferPoint", "—", "—", "Not implemented", "N/A", "Expect noSuchObject."),
    so("upsConfig", "1.3.6.1.2.1.33.1.9.10", "upsConfigHighVoltageTransferPoint", "—", "—", "Not implemented", "N/A", "Expect noSuchObject."),
]


def st(test_id: str, name: str, applies: str, procedure: str, criteria: str, evidence: str,
       oid_scope: str = "", notes: str = "") -> SnmpTestRow:
    return SnmpTestRow("SNMP Test Procedures", test_id, name, applies, procedure, criteria, evidence, oid_scope, notes)


SNMP_TEST_ROWS: List[SnmpTestRow] = [
    st("SNMP-001", "RFC 1628 OID inventory walk",
       "UPS with SNMP interface",
       tf(L("SNMP-walk the UPS-MIB tree at 1.3.6.1.2.1.33 against the OID Inventory section below. Capture each numeric OID address, returned type, access, scaling, raw value, and decoded value. Use numeric addresses; do not substitute serial command keys (MAN, ST1, etc.) as test identifiers.")),
       tf(L("PASS if every OID listed Implemented in the inventory responds with the expected type/scaling and a value consistent with current UPS state; OIDs listed Not Implemented return noSuchObject/noSuchName; OIDs listed Stub return the documented constant. FAIL on missing implemented OID, wrong scaling, or undocumented response.")),
       "SNMP walk export with numeric OIDs, decoded values, and inventory cross-reference.",
       "All 79 RFC 1628 OIDs (1.3.6.1.2.1.33.1.1 - 1.3.6.1.2.1.33.2.0.4)"),
    st("SNMP-002", "Identity and configuration OIDs",
       "UPS with SNMP interface",
       tf(L("Get each OID in upsIdent (1.3.6.1.2.1.33.1.1.1-.4) and upsConfig (1.3.6.1.2.1.33.1.9.1-.8). Compare returned manufacturer, model, software version, UPS name, nominal input/output V/F, output VA/W, low-battery time, and audible/battleshort field against nameplate, configuration inputs, and local display.")),
       tf(L("PASS if .1.1.1-.4 match nameplate and .1.9.1-.8 match Configuration Inputs (within nominal tolerances). FAIL on wrong string, wrong nominal rating, or missing OID that is not approved N/A. OIDs .1.1.5, .1.9.9, .1.9.10 must return noSuchObject (they are not implemented).")),
       "SNMP get transcript, nameplate photo, Configuration Inputs comparison table.",
       "1.3.6.1.2.1.33.1.1.x; 1.3.6.1.2.1.33.1.9.x"),
    st("SNMP-003", "Battery and input telemetry OIDs",
       "Battery-backed UPS with SNMP interface",
       tf(L("In utility mode and battery mode at representative load, poll upsBattery (1.3.6.1.2.1.33.1.2.1-.7) and upsInput (1.3.6.1.2.1.33.1.3.2, .3.1.2, .3.1.3). Apply x10 scaling on voltage/frequency/current OIDs. Compare to calibrated reference and to induced UPS state.")),
       tf(L("PASS if status OIDs match actual UPS mode within snmp_oid_poll_cycle_limit_s="), F("snmp_oid_poll_cycle_limit_s", "0"), L(" s and numeric OIDs are within +/-"), F("oid_value_tolerance_pct", "0"), L(" percent of calibrated reference. upsBatteryTemperature (.1.2.7) reports tAmb, not cell temperature. Input OIDs .1.3.1, .1.3.3.1.4, .1.3.3.1.5 must return noSuchObject (not implemented).")),
       "Timestamped SNMP telemetry, calibrated meter references, mode log.",
       "1.3.6.1.2.1.33.1.2.x; 1.3.6.1.2.1.33.1.3.x"),
    st("SNMP-004", "Output and bypass telemetry OIDs",
       "AC-output UPS with SNMP interface",
       tf(L("Poll upsOutput (1.3.6.1.2.1.33.1.4.1-.4.1.5) in normal, battery, overload, and output-off states. Poll upsBypass (1.3.6.1.2.1.33.1.5.1, .5.2, .5.3.1.2-.5.3.1.4) with bypass inactive and (if equipped) bypass active.")),
       tf(L("PASS if upsOutputSource enum matches state (0=other, 1=battery, 2=bypass, 3=normal, 4=booster, 5=reducer), output voltage/current/power/percent-load are within +/-"), F("oid_value_tolerance_pct", "0"), L(" percent of calibrated reference, and bypass OIDs return zero when bypass is inactive. upsBypassCurrent (.1.5.3.1.3) and upsBypassPower (.1.5.3.1.4) are documented hardcoded-zero stubs.")),
       "SNMP captures across modes, output analyzer log, bypass mode evidence.",
       "1.3.6.1.2.1.33.1.4.x; 1.3.6.1.2.1.33.1.5.x"),
    st("SNMP-005", "Alarm OIDs and ST5 bit mapping",
       "UPS with SNMP alarm support",
       tf(L("By approved safe methods, induce each trap-capable alarm and verify the ST5 bit plus the corresponding alarm OID entry in 1.3.6.1.2.1.33.1.6.3.x. Trap-capable set: .3.2 (OnBattery, Bit 2), .3.5 (TempBad, Bit 1), .3.6 (InputBad, Bit 2), .3.7 (OutputBad, Bit 3), .3.8 (OutputOverload, Bit 4), .3.11 (OutputOffAsRequested, Bit 6), .3.16 (FanFailure, Bit 10), and .3.18 (GeneralFault, Bit 12, FA10362 build only).")),
       tf(L("PASS if each induced alarm asserts on its ST5 bit and on its alarm OID within snmp_oid_poll_cycle_limit_s="), F("snmp_oid_poll_cycle_limit_s", "0"), L(" s, the alarm table entry shows correct OID and description, and the alarm clears when the condition clears. FAIL on missed assertion, wrong OID, or stuck/duplicate entry. OIDs documented empty-field (Bits 5, 7, 8, 9, 11, 13-15) must remain zero and must not generate alarm-table entries.")),
       "Alarm induction log, ST5 capture, alarm-table walk, clear evidence.",
       "1.3.6.1.2.1.33.1.6.3.x"),
    st("SNMP-006", "Trap notification behavior",
       "UPS with SNMP trap support",
       tf(L("Configure NetAgent trap destination to a test NMS/trap receiver. Induce each trap-capable transition: 0->1 (alarm onset) and 1->0 (alarm clear). Verify reception of upsTrapAlarmEntryAdded (1.3.6.1.2.1.33.2.0.3) and upsTrapAlarmEntryRemoved (1.3.6.1.2.1.33.2.0.4). Verify upsTrapOnBattery (1.3.6.1.2.1.33.2.0.1) on utility-loss event. Confirm upsTrapTestCompleted (1.3.6.1.2.1.33.2.0.2) does NOT fire (test lifecycle not implemented).")),
       tf(L("PASS if Added/Removed traps arrive within snmp_trap_latency_limit_s="), F("snmp_trap_latency_limit_s", "0"), L(" s of each transition for all 7 active alarms, upsTrapOnBattery arrives within the same window on Bit 2 onset, no traps arrive for OIDs documented as empty/stub, and upsTrapTestCompleted is never received. Document overlap behavior if NetAgent emits both upsTrapOnBattery and upsTrapAlarmEntryAdded for the same Bit 2 event.")),
       "Trap receiver log with timestamps, NetAgent destination config, alarm induction record.",
       "1.3.6.1.2.1.33.2.0.1 - .2.0.4"),
    st("SNMP-007", "Control OID writes (authorized only)",
       "UPS with SNMP control authorization",
       tf(L("With written authorization and a safe load, exercise control OIDs by numeric address only: 1.3.6.1.2.1.33.1.8.1 (shutdown type, expect SDA writable only from UPS_ON_BAT, UPS_ON_UTIL, UPS_EXT_DC_ON), 1.3.6.1.2.1.33.1.8.2 (PSD shutdown delay), 1.3.6.1.2.1.33.1.8.3 (STD startup delay from UPS_OFF), 1.3.6.1.2.1.33.1.8.4 (RWD reboot with duration), and 1.3.6.1.2.1.33.1.8.5 (ATR auto-restart, read-only despite snmp.h Poll+Set label).")),
       tf(L("PASS if accepted writes produce the approved behavior, countdowns match commanded values, recovery is controlled, invalid/out-of-state writes are rejected, and ATR (.1.8.5) writes return noSuchAccess or are silently ignored. FAIL on unexpected shutdown, missed restart, stuck delay, latched state, or accepted write to a read-only OID.")),
       "Authorized SNMP set/get transcript, state log, event log, recovery evidence.",
       "1.3.6.1.2.1.33.1.8.x"),
    st("SNMP-008", "Not-implemented and stub OID handling",
       "UPS with SNMP interface",
       tf(L("Negative-test the OIDs documented Not Implemented or Stub in the OID Inventory: 1.3.6.1.2.1.33.1.1.5, all of 1.3.6.1.2.1.33.1.3.1, .3.1.4, .3.1.5, alarm OIDs .1.6.3.1, .3.3, .3.4, .3.9, .3.10, .3.12, .3.13, .3.14, .3.15, .3.17, .3.18 (non-FA10362), .3.19, .3.20, .3.21, .3.22, .3.23, .3.24, all of 1.3.6.1.2.1.33.1.7.x (test lifecycle), upsTrapTestCompleted (1.3.6.1.2.1.33.2.0.2), config transfer points .1.9.9, .1.9.10, and audible status .1.9.8 (non-FA00007).")),
       tf(L("PASS if each Not Implemented OID returns noSuchObject/noSuchName, each Stub OID returns its documented constant (e.g. upsTestResultsSummary always 1, upsBypassCurrent always 0), each empty-field alarm OID returns zero and never generates a trap, and no negative-test OID produces misleading live data or false PASS path. FAIL on any silently-implemented or undocumented response.")),
       "Negative SNMP get/walk transcript, disposition table cross-referencing OID Inventory.",
       "Not-implemented and stub OIDs from inventory"),
    st("SNMP-009", "OID poll-cycle latency and aliasing",
       "UPS with SNMP interface",
       tf(L("Timestamp physical state changes versus SNMP observations for transition-sensitive OIDs: upsBatteryStatus (1.3.6.1.2.1.33.1.2.1), upsSecondsOnBattery (.1.2.2), upsInputFrequency (.1.3.3.1.2), upsInputVoltage (.1.3.3.1.3), upsOutputSource (.1.4.1), active alarm OIDs under 1.3.6.1.2.1.33.1.6.3, and trap OIDs under 1.3.6.1.2.1.33.2. Run stable input loss/return AND a sub-poll-cycle toggle (e.g. 2 s input chop). Background: 25-command round-robin poll = ~25 s worst-case staleness per OID.")),
       tf(L("PASS if stable transitions appear on the applicable OID within snmp_oid_poll_cycle_limit_s="), F("snmp_oid_poll_cycle_limit_s", "0"), L(" s and traps within snmp_trap_latency_limit_s="), F("snmp_trap_latency_limit_s", "0"), L(" s. Sub-cycle toggles WILL alias (Nyquist violation) - the report must document this and must NOT use SNMP timing as evidence of sub-cycle event capture. FAIL if stable transitions exceed the poll-cycle limit or traps exceed the trap latency limit.")),
       "Physical-trigger timestamps, SNMP poll log, trap log, latency calculation, aliasing note.",
       "Transition-sensitive OIDs (see procedure)"),
]


PREREQUISITE_GATES: List[PrerequisiteGate] = [
    PrerequisiteGate("PG-001", "Configuration freeze", "Freeze UPS model, PDC/acquisition limits, firmware/configuration revision, battery chemistry, and operating modes before powered testing.", "All powered and dimensional rows", "Configuration Inputs review export, PDC/drawing revision list, firmware/configuration ID.", "All matrix, UL, inspection, and SNMP rows"),
    PrerequisiteGate("PG-002", "Source-document revision freeze", "Record exact local source files, revisions/dates, and any official-current-revision check before release.", "All standards-derived rows", "Source Documents sheet complete; official revision check or open-item disposition.", "All standards rows; UL Tests; Source Traceability"),
    PrerequisiteGate("PG-003", "Instrument calibration approval", "Confirm each required instrument has manufacturer/model/serial/asset ID, calibration status, due date, and certificate/report reference.", "All measured tests", "Test Equipment sheet complete with Current/Lab Report/N/A disposition and certificate evidence.", "All quantitative rows"),
    PrerequisiteGate("PG-004", "Safety review approval", "Approve powered, high-energy, lithium, destructive, and fault-test methods before execution.", "Powered, lithium, fault, dielectric, abuse, and short-circuit tests", "Safety review record, hazard controls, emergency response plan, approved deviations.", "UPS-24765-004/005/023/025/027; UPS-LI-001 through UPS-LI-011; UL fault tests"),
    PrerequisiteGate("PG-005", "Battery preconditioning/full-charge verification", "Verify full charge/SOC, termination current, rest period, battery temperature, pack balance, charger profile, and BMS state before runtime or abuse testing.", "Runtime, battery, and lithium tests", "Preconditioning log, SOC/BMS capture, charger profile ID, battery temperature/balance record.", "UPS-24765-023; UPS-24765-024; UPS-24765-027; UPS-LI-003 through UPS-LI-011; UPS-INT-017"),
    PrerequisiteGate("PG-006", "BMS/charger firmware verification", "Freeze BMS hardware, BMS firmware/checksum, charger firmware/profile, and approved lithium safety-data-package values.", "Lithium battery UPS", "BMS/charger identification record, firmware/config checksum, safety data package ID.", "UPS-LI-001 through UPS-LI-011; INS-LI-004; INS-LI-014; UPS-INT-023"),
    PrerequisiteGate("PG-007", "Thermal sensor map approval", "Approve critical component list, max ratings, sensor locations, airflow/orientation, ambient derating method, and charger/battery worst-case state.", "Thermal tests", "Critical Components sheet, sensor map, airflow/orientation diagram, component rating evidence.", "UPS-24765-034; UPS-INT-013; UPS-INT-020; UPS-INT-021"),
    PrerequisiteGate("PG-008", "SNMP card/security/trap setup", "Freeze SNMP card firmware, access/security settings, required/optional OID disposition, trap destinations, and NMS receiver configuration.", "SNMP rows and remote-operation rows", "SNMP configuration export, trap destination proof, required OID list, security/access approval.", "UPS-24765-037; SNMP-001 through SNMP-009; OID-001 through OID-079"),
    PrerequisiteGate("PG-009", "Deviation/N/A approval", "Approve N/A, DEFERRED, waiver, deviation, or report-controlled dispositions before final sign-off.", "All rows with N/A/DEFERRED/report-controlled criteria", "Deviation/waiver log with owner, rationale, affected row IDs, and closure path.", "All rows"),
]


CRITICAL_COMPONENT_TEMPLATES: List[CriticalComponentTemplate] = [
    CriticalComponentTemplate("CC-001", "PFC/front end", notes="Populate component, rating, and sensor details before UPS-INT-020/021."),
    CriticalComponentTemplate("CC-002", "Inverter", notes="Populate switching devices, magnetics, and heatsink hot spots as applicable."),
    CriticalComponentTemplate("CC-003", "Charger", notes="Include charger power stage and control components under worst-case charging."),
    CriticalComponentTemplate("CC-004", "BMS", notes="Include BMS board, pack sensors, and protection devices for lithium configurations."),
    CriticalComponentTemplate("CC-005", "Battery pack", notes="Include cell/module hot spots, terminals, interconnects, and enclosure locations."),
    CriticalComponentTemplate("CC-006", "Static transfer/bypass", notes="Include static switch, relay, bypass path, and output transfer components."),
    CriticalComponentTemplate("CC-007", "Output filter", notes="Include inductors, capacitors, damping resistors, and bus hardware."),
    CriticalComponentTemplate("CC-008", "Input/output wiring", notes="Include high-current terminals, lugs, bus bars, and harness hot spots."),
    CriticalComponentTemplate("CC-009", "Control firmware/HMI", notes="Include local electronics requiring temperature margin evidence."),
    CriticalComponentTemplate("CC-010", "SNMP/communication card", notes="Include communication card thermal and configuration-sensitive locations."),
    CriticalComponentTemplate("CC-011", "Thermal system", notes="Include fans, filters, ducts, heatsinks, and airflow restrictions."),
    CriticalComponentTemplate("CC-012", "Product-specific component", notes="Reserved for additional critical component identified by design review."),
]


EXTERNAL_LIMIT_REFERENCES: List[ExternalLimitReference] = [
    ExternalLimitReference("ELR-001", "MIL-DTL-901 / MIL-S-901", "UPS-24765-029", "Shock qualification method/report", "Grade/class/type acceptance remains controlled by the lab report.", "Report-controlled", "Shock qualification report with measured response and acceptance statement."),
    ExternalLimitReference("ELR-002", "MIL-STD-167-1", "UPS-24765-030", "Type I vibration procedure/report", "Vibration profile, fixture, sweep, resonance, and functional acceptance remain controlled by the lab report.", "Report-controlled", "Vibration qualification report."),
    ExternalLimitReference("ELR-003", "MIL-STD-461", "UPS-24765-033; UPS-1399-008", "Applicable CE/CS/RE/RS methods and curves", "EMI/EMC limits and margins remain controlled by report unless digitized later.", "Report-controlled", "EMI/EMC report with measured value, limit, and margin."),
    ExternalLimitReference("ELR-004", "MIL-STD-810", "UPS-24765-036", "Humidity/environmental method profile", "Humidity/environmental exposure profile and functional acceptance remain controlled by report.", "Report-controlled", "Environmental report."),
    ExternalLimitReference("ELR-005", "MIL-STD-1474", "UPS-24765-031", "Airborne noise method/limit", "Detailed acoustic method and governing limit remain controlled by standard/report when stricter than PDC value.", "Report-controlled", "Acoustic report or digitized limit table."),
    ExternalLimitReference("ELR-006", "MIL-STD-740-2", "UPS-24765-032", "Structureborne noise octave-band limits", "Octave-band limits are not digitized in this workbook.", "Not digitized", "Structureborne-noise report with limit/margin table."),
    ExternalLimitReference("ELR-007", "MIL-STD-1399 Figures 22-25", "UPS-1399-008; UPS-24765-009", "Current waveform emission curves", "Graphical current waveform limits are not digitized in this workbook.", "Not digitized", "Current waveform report or digitized curve table."),
    ExternalLimitReference("ELR-008", "MIL-STD-1399 Figure 26", "UPS-1399-015", "Type I inrush current curve", "Type I inrush remains curve/report controlled; Type II/III Figure 27 is digitized separately.", "Not digitized", "Type I inrush report or digitized Figure 26 table."),
]


def _ei(**kwargs: str) -> ExecutionInfo:
    return ExecutionInfo(**kwargs)


EXECUTION_INFO_OVERRIDES: Dict[str, ExecutionInfo] = {
    "UPS-24765-002": _ei(primary_measured_quantity="Dimensions, weight, and CoG", upper_limit="Configuration Inputs size/weight/CoG envelope", unit="mixed", limit_source="Configuration Inputs / PDC envelope", operating_mode="Unpowered", subsystem_under_stress="Mechanical envelope", setup_lock_fields="Drawing revision, installed configuration, battery configuration, scale/dimensional tool ID", prerequisite_gate_id="PG-001"),
    "UPS-24765-003": _ei(primary_measured_quantity="Minimum creepage and clearance", lower_limit="=IF(AND(creepage_required_mm=\"\",clearance_required_mm=\"\"),\"\",creepage_required_mm&\" creepage / \"&clearance_required_mm&\" clearance\")", unit="mm", limit_source="creepage_required_mm / clearance_required_mm", operating_mode="Unpowered", subsystem_under_stress="Insulation system", setup_lock_fields="Voltage class, pollution degree/design file, measurement tool ID", prerequisite_gate_id="PG-001"),
    "UPS-24765-023": _ei(primary_measured_quantity="Battery runtime", lower_limit="=battery_runtime_required_min", unit="min", limit_source="battery_runtime_required_min", operating_mode="Battery", subsystem_under_stress="Battery pack, inverter, BMS, charger state", setup_lock_fields="Input absent, rated load/PF, SOC/full charge, termination current, rest period, battery temperature, pack balance, charger profile, BMS state", prerequisite_gate_id="PG-005"),
    "UPS-24765-027": _ei(primary_measured_quantity="Battery shutdown voltage", lower_limit="=IF(battery_low_voltage_threshold_v=\"\",\"\",battery_low_voltage_threshold_v)", unit="VDC", limit_source="battery_low_voltage_threshold_v", operating_mode="Battery depletion", subsystem_under_stress="Battery pack, BMS, inverter shutdown", setup_lock_fields="Rated load, BMS firmware, low-voltage threshold source, battery temperature", prerequisite_gate_id="PG-005"),
    "UPS-LI-001": _ei(primary_measured_quantity="Safety data package completeness", unit="checklist", limit_source="NAVSEA S9310 and battery_safety_data_package_id", operating_mode="Document review", subsystem_under_stress="Lithium battery system", setup_lock_fields="Cell identity, BMS identity/firmware, charger profile, pack configuration, SDP revision", prerequisite_gate_id="PG-004"),
    "UPS-INT-020": _ei(primary_measured_quantity="Thermal margin", lower_limit="=thermal_margin_min_c", unit="deg C", limit_source="thermal_margin_min_c and Critical Components sheet", operating_mode="Thermal steady state", subsystem_under_stress="Critical components", setup_lock_fields="Critical component list, sensor map, ambient, airflow/orientation, max ambient derating", prerequisite_gate_id="PG-007"),
    "UPS-INT-021": _ei(primary_measured_quantity="Worst-case thermal margin", lower_limit="=thermal_margin_min_c", unit="deg C", limit_source="thermal_margin_min_c and Critical Components sheet", operating_mode="Low-line full-load charging thermal worst case", subsystem_under_stress="Critical components, charger, battery, airflow", setup_lock_fields="Low-line input, 100 percent load, charger state, battery state, airflow/orientation, ambient", prerequisite_gate_id="PG-007"),
    "SNMP-001": _ei(primary_measured_quantity="OID inventory response", unit="OID response", limit_source="snmp-and-rfc1628.md required OID map", operating_mode="SNMP polling", subsystem_under_stress="SNMP card / firmware interface", setup_lock_fields="SNMP card firmware, security settings, trap destination, required OID list", prerequisite_gate_id="PG-008"),
    "INS-SIZE-001": _ei(primary_measured_quantity="UPS width", upper_limit="=IF(max_width_in=\"\",\"\",max_width_in)", unit="in", limit_source="max_width_in", operating_mode="Unpowered", subsystem_under_stress="Mechanical envelope", setup_lock_fields="Drawing revision, installed protrusions, dimensional tool ID", prerequisite_gate_id="PG-001"),
    "INS-SIZE-002": _ei(primary_measured_quantity="UPS depth", upper_limit="=IF(max_depth_in=\"\",\"\",max_depth_in)", unit="in", limit_source="max_depth_in", operating_mode="Unpowered", subsystem_under_stress="Mechanical envelope", setup_lock_fields="Drawing revision, installed connectors/handles, dimensional tool ID", prerequisite_gate_id="PG-001"),
    "INS-SIZE-003": _ei(primary_measured_quantity="UPS height", upper_limit="=IF(max_height_in=\"\",\"\",max_height_in)", unit="in", limit_source="max_height_in", operating_mode="Unpowered", subsystem_under_stress="Mechanical envelope", setup_lock_fields="Drawing revision, installed feet/rails/covers, dimensional tool ID", prerequisite_gate_id="PG-001"),
    "INS-SIZE-004": _ei(primary_measured_quantity="UPS-only weight", upper_limit="=IF(max_ups_only_weight_lb=\"\",\"\",max_ups_only_weight_lb)", unit="lb", limit_source="max_ups_only_weight_lb", operating_mode="Unpowered", subsystem_under_stress="Mechanical weight", setup_lock_fields="Battery removed/isolated state, scale ID, tare method", prerequisite_gate_id="PG-003"),
    "INS-SIZE-005": _ei(primary_measured_quantity="UPS plus battery weight", upper_limit="=IF(max_ups_battery_weight_lb=\"\",\"\",max_ups_battery_weight_lb)", unit="lb", limit_source="max_ups_battery_weight_lb", operating_mode="Unpowered", subsystem_under_stress="Mechanical weight", setup_lock_fields="Battery configuration, scale ID, tare method", prerequisite_gate_id="PG-003"),
    "INS-SIZE-006": _ei(primary_measured_quantity="CoG X/Y/Z", lower_limit="=IF(AND(cog_x_min_in=\"\",cog_y_min_in=\"\",cog_z_min_in=\"\"),\"\",cog_x_min_in&\" X / \"&cog_y_min_in&\" Y / \"&cog_z_min_in&\" Z\")", upper_limit="=IF(AND(cog_x_max_in=\"\",cog_y_max_in=\"\",cog_z_max_in=\"\"),\"\",cog_x_max_in&\" X / \"&cog_y_max_in&\" Y / \"&cog_z_max_in&\" Z\")", unit="in", limit_source="cog_x/y/z min/max and cog_reference_origin", operating_mode="Unpowered", subsystem_under_stress="Mechanical envelope", setup_lock_fields="CoG method, fixture, battery configuration, reference datum", prerequisite_gate_id="PG-003"),
}


HANDOFF_SHEETS: List[HandoffSheet] = [
    HandoffSheet("README", "Workbook purpose, source table, color legend, build/change notes.", "Purpose, sources, legend, generated row counts, change log."),
    HandoffSheet("Configuration Inputs", "Editable inputs (Input) and derived calculations (Calculation) for the matrix. Input rows are yellow; Calculation rows are blue.", "Type, Category, Parameter Key, Display Label, Value/Formula, Unit, Source, Comment."),
    HandoffSheet("Test Equipment", "Equipment, calibration, asset, and certificate tracking for instruments used during validation.", "Equipment ID, type, manufacturer, model, serial number, calibration dates/status, range/accuracy, used-by IDs, certificate/evidence file."),
    HandoffSheet("Prerequisite Gates", "Template approval gates required before execution or sign-off.", "Gate ID, purpose, required evidence, linked IDs, status, approval/evidence."),
    HandoffSheet("Critical Components", "Product-specific thermal critical-component template for ratings, sensor locations, airflow/orientation, and margin evidence.", "Component ID, subsystem, location, max rating, sensor, derating method, worst-case state, evidence."),
    HandoffSheet("External Limit References", "Controlled attachment/report references for standards whose detailed limits are not digitized in the workbook.", "Reference ID, standard, affected rows, figure/table/method, measured value, limit, margin, disposition."),
    HandoffSheet("Test Matrix", "Standards and internal FAT matrix with formula-driven procedures and criteria. SNMP tests live on the SNMP Testing tab.", "ID, source, applies, Procedure (Setpoints), Pass/Fail (Numeric), evidence, result."),
    HandoffSheet("UL Tests", "UL 60950-1 (T-01..T-35) and UL 1778 (U-01..U-25) safety validation tests in the Test Matrix format.", "Section (UL 60950-1 or UL 1778), Test ID, clause, applies, procedure, pass/fail, evidence, result."),
    HandoffSheet("Inspection Checklist", "Granular mechanical, size/weight, enclosure, and lithium safeguard inspections.", "Item ID, parent ID, inspection item, procedure, criteria, photo, result, initials."),
    HandoffSheet("SNMP Testing", "Dedicated SNMP test procedures plus a complete RFC 1628 OID inventory (79 inventory rows: 75 UPS-MIB object rows across 9 object groups plus 4 trap notification rows) with implementation status and trap capability.", "Section, ID, OID Address, Object/Test Name, Status, Cmd, Firmware Variable, Trap, Procedure, Pass/Fail, Result."),
    HandoffSheet("Threshold Calculations", "Formula-driven derived limits and load setpoints.", "Threshold, value formula, unit, used by rows."),
    HandoffSheet("Evidence and Results", "Measurement and objective-evidence capture rows for every generated matrix, UL, inspection, SNMP test, and SNMP OID row.", "ID, measured value, lower/upper limit, margin, uncertainty, instrument ID, calibration status, sample window, result, evidence link, reviewer."),
    HandoffSheet("Source Traceability", "Source linkage for each generated row family.", "ID, row family, source reference, local source, revision/date, extraction status, gate/reference links."),
    HandoffSheet("Open Items", "Known scope decisions and gaps.", "Item, why, proposed resolution, owner, disposition."),
]


OPEN_ITEMS: List[OpenItem] = [
    OpenItem("External referenced standards with non-digitized limits", "MIL-S-901/MIL-DTL-901, MIL-STD-461, MIL-STD-810, MIL-STD-167-1, MIL-STD-1474, and MIL-STD-740-2 contain detailed procedures/curves outside the extracted numeric scope.", "Cite referenced reports now; digitize numeric curves or procedures only when those standards are brought into scope."),
    OpenItem("MIL-STD-1399 graphical current waveform curves", "Figures 22-25 remain curve-based, and Type I inrush Figure 26 is not digitized. Type II/III Figure 27 inrush limits are represented from surge_current_limits_tables.md.", "Attach current waveform reports for Figures 22-25 and digitize Figure 26 if Type I inrush must be automated."),
    OpenItem("Official source revision reconciliation", "Local source files have recorded local revision/date fields, but those fields do not prove the latest official standards are in this repository.", "Before release, verify each source against the official standards source and record the revision check or contract-approved source baseline."),
    OpenItem("Product size, weight, and CoG limits", "UPS-24765-002 and INS-SIZE-001 through INS-SIZE-006 require spreadsheet-visible numeric limits, but product PDC/acquisition envelope values are not yet populated.", "Populate max_width_in, max_depth_in, max_height_in, max_ups_only_weight_lb, max_ups_battery_weight_lb, cog_x/y/z min/max, and cog_reference_origin from controlled drawings/PDC."),
    OpenItem("Product-specific safety thresholds", "Creepage, clearance, battery low-voltage shutdown, lithium max charge voltage, published capacity, and ADC LSB tolerance remain product-specific blanks.", "Populate these Configuration Inputs from approved design files, battery SDP, BMS/charger settings, and internal FAT requirements before execution."),
    OpenItem("PDC efficiency conflict", "FM00038L estimated efficiency is below the default MIL-DTL 90 percent criterion.", "Keep efficiency_min_pct editable and reconcile with contract/PDC before final pass/fail use."),
    OpenItem("Lithium battery product data", "FM00038L is lead acid; lithium rows need actual cell, BMS, charger, and safety data package values.", "Keep lithium rows gated by battery_chemistry and populate SDP-specific inputs when available."),
    OpenItem("Thermal critical component list", "Component ratings and sensor locations are product-specific.", "Add product component table with max rated temperatures and required margins."),
    OpenItem("SNMP/RFC 1628 SNMP card configuration", "snmp-and-rfc1628.md maps the firmware OID behavior, but required/optional status, SNMP card firmware, security settings, and customer trap expectations remain product/configuration specific.", "Populate snmp_required_oid_list for the contract/PDC and record SNMP card firmware, access control, trap destinations, and required/optional disposition before final test."),
]


def source_doc_lookup() -> Dict[str, SourceDocument]:
    return {doc.file_name: doc for doc in SOURCE_DOCUMENTS}
