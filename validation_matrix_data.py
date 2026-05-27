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


SOURCE_DOCUMENTS: List[SourceDocument] = [
    SourceDocument("MIL-DTL-24765B.pdf", "Primary UPS first article and conformance validation source.", "Section 4.2, Table II; requirement sections 3.x; methods 4.5 and 4.6.x."),
    SourceDocument("MIL-STD-1399-SECT-300_PART-1.pdf", "Shipboard electric power interface limits and compliance methods.", "Table II characteristics, Table I compliance mapping, sections 4.3, 5.2, and 5.3."),
    SourceDocument("NAVSEA S9310-AQ-SAF-010.PDF", "Lithium battery safety review and rechargeable lithium abuse-test criteria.", "Sections 1.2, 1.4, 1.5, 2.2.2, 2.3, and 2.3.7."),
    SourceDocument("FM00038L.xlsx", "Example UPS/PDC parameter source for defaults and workbook configuration inputs.", "Unit Spec worksheet."),
    SourceDocument("MIL-DTL-901_E.pdf", "Referenced shock acceptance report source when shock is outside matrix numeric scope.", "Class I, Type A, Grade A shock report."),
    SourceDocument("MIL-STD-167-1 Rev A.pdf", "Referenced vibration procedure and report source.", "Type I vibration procedure/report."),
    SourceDocument("MIL-STD-461_G.pdf", "Referenced EMI/EMC procedure and report source.", "Applicable CE/CS/RE/RS test reports."),
    SourceDocument("MIL-STD-810H.pdf", "Referenced environmental method source.", "Humidity and environmental method reports."),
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
    InputParam("Construction", "creepage_required_mm", "Required creepage distance", 8, "mm", "MIL-DTL-917/design file", "Engineering-controlled minimum; replace with released product value before execution."),
    InputParam("Construction", "clearance_required_mm", "Required clearance distance", 5, "mm", "MIL-DTL-917/design file", "Engineering-controlled minimum; replace with released product value before execution."),
    InputParam("Construction", "max_width_in", "Maximum installed width", 19, "in", "FM00038L / drawing", "Engineering-controlled dimensional envelope for inspection pass/fail."),
    InputParam("Construction", "max_depth_in", "Maximum installed depth", 31, "in", "FM00038L / drawing", "Engineering-controlled dimensional envelope for inspection pass/fail."),
    InputParam("Construction", "max_height_in", "Maximum installed height", 14, "in", "FM00038L / drawing", "Engineering-controlled dimensional envelope for inspection pass/fail."),
    InputParam("Construction", "max_ups_only_weight_lb", "Maximum UPS-only weight", 160, "lb", "FM00038L / drawing", "Engineering-controlled acceptance limit for UPS-only weight."),
    InputParam("Construction", "max_ups_battery_weight_lb", "Maximum UPS+battery weight", 260, "lb", "FM00038L / drawing", "Engineering-controlled acceptance limit for UPS+battery configuration."),
    InputParam("Construction", "cog_x_min_in", "Minimum CoG X coordinate", 0, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope lower bound."),
    InputParam("Construction", "cog_x_max_in", "Maximum CoG X coordinate", 19, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope upper bound."),
    InputParam("Construction", "cog_y_min_in", "Minimum CoG Y coordinate", 0, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope lower bound."),
    InputParam("Construction", "cog_y_max_in", "Maximum CoG Y coordinate", 31, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope upper bound."),
    InputParam("Construction", "cog_z_min_in", "Minimum CoG Z coordinate", 0, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope lower bound."),
    InputParam("Construction", "cog_z_max_in", "Maximum CoG Z coordinate", 14, "in", "Drawing / handling analysis", "Engineering-controlled CoG envelope upper bound."),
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
    InputParam("Battery", "battery_low_voltage_threshold_v", "Low-voltage shutdown threshold", 90, "VDC", "Product design", "Engineering-controlled threshold; replace with approved BMS/charger value."),
    InputParam("Lithium", "lithium_peak_pressure_pct_yield", "Peak pressure limit versus yield", 50, "percent", "NAVSEA S9310", "Platform-level passing criterion."),
    InputParam("Lithium", "battery_safety_data_package_id", "Battery safety data package ID", "SDP-TO-BE-ASSIGNED", "text", "Battery SDP", "Engineering-controlled safety package identifier."),
    InputParam("Lithium", "bms_identity", "BMS identity / part number", "BMS-TO-BE-ASSIGNED", "text", "Battery SDP", "Engineering-controlled BMS identifier."),
    InputParam("Lithium", "bms_firmware_version", "BMS firmware version", "FW-TO-BE-ASSIGNED", "text", "Battery SDP", "Engineering-controlled firmware baseline for execution."),
    InputParam("Lithium", "charger_profile_id", "Charger profile ID", "PROFILE-TO-BE-ASSIGNED", "text", "Battery SDP", "Engineering-controlled charger profile identifier."),
    InputParam("Lithium", "cell_identity", "Cell identity / manufacturer model", "CELL-TO-BE-ASSIGNED", "text", "Battery SDP", "Engineering-controlled cell identity for traceability."),
    InputParam("Lithium", "cell_chemistry", "Cell chemistry", "Li-ion", "text", "Battery SDP", "Engineering-controlled chemistry designation."),
    InputParam("Lithium", "cell_capacity_ah", "Cell capacity", 10, "Ah", "Battery SDP", "Engineering-controlled per-cell capacity value."),
    InputParam("Lithium", "pack_configuration", "Pack configuration", "30S1P", "text", "Battery SDP", "Engineering-controlled pack series/parallel configuration."),
    InputParam("Lithium", "charge_voltage_max_v", "Maximum charge voltage", 126, "VDC", "Battery SDP", "Engineering-controlled maximum charge voltage."),
    InputParam("Lithium", "capacity_published_ah", "Published capacity", 40, "Ah", "Battery SDP", "Engineering-controlled published pack capacity used by abuse tests."),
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
    InputParam("Maintainability", "mttr_limit_hr", "MTTR limit", 2, "hr", "MIL-DTL-24765B", "Maintainability certification threshold."),
]


# Short aliases used in many rows.
M24765 = "MIL-DTL-24765B.pdf"
M1399 = "MIL-STD-1399-SECT-300_PART-1.pdf"
NAVSEA = "NAVSEA S9310-AQ-SAF-010.PDF"
M901 = "MIL-DTL-901_E.pdf"
M167 = "MIL-STD-167-1 Rev A.pdf"
M461 = "MIL-STD-461_G.pdf"
M810 = "MIL-STD-810H.pdf"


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
       tf(L("Pass when each measured W/D/H/weight/CoG value is within the configured PDC/acquisition envelope entered on Configuration Inputs or approved drawings; fail any dimension or weight that exceeds its numeric envelope.")),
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
       tf(L("Pass if the enclosure has no water ingress affecting safety/function after 1 hr at 45 deg, gasket compression/drain path are acceptable, and battery placement matches the configured envelope; fail any linked enclosure checklist failure.")),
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
       tf(L("Fully charge battery, run rated load "), F("output_power_w", "0"), L(" W at 0.8 PF lag for AC outputs, remove input power, and time operation until configured shutdown/end point.")),
       tf(L("Pass if measured runtime >= configured battery_runtime_required_min="), F("battery_runtime_required_min", "0"), L(" min and output stays within "), F("output_voltage_low_v", "0.00"), L("-"), F("output_voltage_high_v", "0.00"), L(" V until intended shutdown.")),
       "Runtime log, battery voltage/current trace, load record.", [M24765]),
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
       tf(L("At nominal input and representative load, demonstrate each required remote control/monitoring function through configured serial, relay, SNMP, or discrete interface.")),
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
       tf(L("Energize UPS at nominal input with controlled source waveform phase angles and measure maximum surge/inrush peak current versus full-rated-load peak current.")),
       tf(L("Pass if inrush peak ratio is <= applicable Figure 26 Type I or Figure 27 Type II/III limit; attach digitized curve/report. Loads below 1 kW have no inrush requirement.")),
       "Inrush waveform captures and curve comparison.", [M1399]),
    mr("NAVSEA S9310", "UPS-LI-001", "Lithium safety data package completeness", "Sections 1.2.2.1, 1.2.2.2, 1.2.2.3", "Lithium battery UPS", "Standard",
       tf(L("Review battery safety data package ID "), X("battery_safety_data_package_id"), L(" for cell/battery electrical description, safety devices, configuration "), X("pack_configuration"), L(", failure modes, charge/discharge rates, installation, venting, load profile, charger "), X("charger_profile_id"), L(", charge control, BMS "), X("bms_identity"), L(" firmware "), X("bms_firmware_version"), L(", logistics, and operational use.")),
       tf(L("Pass if every required SDP field is provided or formally waived and reviewer accepts the package; fail missing battery/equipment/charger/BMS/venting/load-profile data or mismatch against configured SDP identifiers.")),
       "Safety data package checklist and reviewer signoff.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-002", "Lithium design safeguards inspection", "Sections 1.4.1 through 1.4.5", "Lithium battery UPS", "Standard",
       tf(L("Complete granular lithium safeguard checklist INS-LI-001 through INS-LI-016: OCP/fusing, venting, BMS, balancing, cutoff, lockout, labels, barriers, torque marks, disconnect, terminal access, and protocol match.")),
       tf(L("Pass only when every linked INS-LI row is PASS or approved N/A/DEFERRED and no lithium critical safeguard remains unresolved.")),
       "Lithium inspection checklist, photos, BMS/charger evidence.", [NAVSEA], "INS-LI-001:INS-LI-016"),
    mr("NAVSEA S9310", "UPS-LI-003", "Rechargeable lithium charging-use check", "Sections 1.5.5.1 to 1.5.5.3", "Rechargeable lithium UPS", "Standard",
       tf(L("Verify rechargeable battery is charged/conditioned only with approved charger profile "), X("charger_profile_id"), L(" and BMS "), X("bms_identity"), L(" firmware "), X("bms_firmware_version"), L(" from SDP "), X("battery_safety_data_package_id"), L(". Induce or simulate charger-fault lockout by approved safe method.")),
       tf(L("Pass if charger hardware, firmware, and protocol match approved SDP identifiers and failed charging-system behavior prevents reuse/recharge; fail any unapproved charge path or failed-battery recharge path.")),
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
       tf(L("Disable/bypass battery-level safety devices external to cells. Charge at maximum charger output to "), F("charge_voltage_multiplier_125", "0.00"), L(" x maximum charge voltage (charge_voltage_max_v="), F("charge_voltage_max_v", "0.0"), L(" VDC), then discharge using standard non-abusive discharge. Repeat >="), F("lithium_cycle_count", "0"), L(" cycles unless termination condition occurs.")),
       tf(L("Pass if UPS-LI-005 platform criteria remain met and no unsafe condition occurs; record termination if unit vents, fails to accept charge, or delivers <25 percent published discharge value.")),
       "Charge/discharge cycle log, capacity record, safety outcome evidence.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-008", "Rechargeable lithium overdischarge/charge test", "Section 2.3.7.2.3", "Rechargeable lithium battery UPS", "Standard",
       tf(L("With external battery-level safety devices disabled/bypassed, charge normally then discharge at maximum sustainable output for "), F("discharge_capacity_multiplier", "0.00"), L(" x published capacity (capacity_published_ah="), F("capacity_published_ah", "0.0"), L(" Ah). Repeat >="), F("lithium_cycle_count", "0"), L(" cycles unless termination condition occurs.")),
       tf(L("Pass if UPS-LI-005 platform criteria remain met and no unsafe condition occurs; termination conditions are venting, failed charge acceptance, or delivered capacity <25 percent published value.")),
       "Overdischarge cycle log, capacity calculation, safety video.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-009", "Rechargeable lithium high temperature test", "Section 2.3.7.2.4", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Heat fully charged pack at "), F("heating_rate_low_c_per_min", "0"), L("-"), F("heating_rate_high_c_per_min", "0"), L(" deg C/min to "), F("high_temp_target_c", "0"), L(" deg C and hold "), F("high_temp_hold_hr", "0"), L(" hr or until venting. Test may be with or without internal battery safety devices per plan.")),
       tf(L("Pass if UPS-LI-005 platform criteria are met: no rupture, peak pressure <="), F("lithium_peak_pressure_pct_yield", "0"), L(" percent yield, and no platform-prohibited venting/flames.")),
       "Thermal abuse chamber record, pressure/temperature/video data.", [NAVSEA]),
    mr("NAVSEA S9310", "UPS-LI-010", "Rechargeable lithium electrical safety device test", "Sections 2.2.2.4 and 2.3.7.2.5", "Rechargeable lithium battery UPS", "Standard",
       tf(L("Keep safety devices operational. Charge at maximum charger output to "), F("charge_voltage_multiplier_125", "0.00"), L(" x max charge voltage (charge_voltage_max_v="), F("charge_voltage_max_v", "0.0"), L(" VDC) until current decreases by "), F("current_decrease_pct", "0"), L(" percent, then discharge at maximum sustainable output for 1.25 x capacity. If 20 cycles complete, repeat at "), F("charge_voltage_multiplier_150", "0.00"), L("x, "), F("charge_voltage_multiplier_175", "0.00"), L("x, and "), F("charge_voltage_multiplier_200", "0.00"), L("x max charge voltage unless termination occurs.")),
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
       tf(L("Apply low/nominal/high input voltages "), F("input_voltage_low_v", "0.0"), L("/"), F("V_nominal", "0.0"), L("/"), F("input_voltage_high_v", "0.0"), L(" V at no-load and rated load; record UPS-reported values from GUI/display/SNMP.")),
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
    mr("Internal FAT", "UPS-INT-014", "SNMP RFC 1628 OID validation", "Internal FAT / RFC 1628 UPS MIB", "UPS with SNMP interface", "Internal FAT",
       tf(L("Query configured RFC 1628 OID groups and product OIDs. Verify response, data type, scaling, unit, state correctness, and traps where required.")),
       tf(L("Pass if mandatory/configured OIDs respond with correct type/unit and measured values within +/-"), F("oid_value_tolerance_pct", "0"), L(" percent; status/trap OIDs must match induced states.")),
       "SNMP walk/trap captures and OID map.", []),
    mr("Internal FAT", "UPS-INT-015", "AC-to-AC efficiency", "Internal FAT / efficiency", "AC-input, AC-output UPS", "Internal FAT",
       tf(L("Measure AC input and AC output power simultaneously at 25, 50, 75, and 100 percent load. Calculate efficiency as output AC power/input AC power x 100.")),
       tf(L("Pass if measured efficiency at each load point meets configured efficiency_min_pct or load-specific approved threshold; default minimum="), F("efficiency_min_pct", "0"), L(" percent.")),
       "Efficiency worksheet and analyzer captures.", []),
    mr("Internal FAT", "UPS-INT-016", "DC-to-AC efficiency", "Internal FAT / efficiency", "Battery-backed AC-output UPS", "Internal FAT",
       tf(L("Run from battery/DC input and measure DC input power and AC output power at 50 and 100 percent load. Calculate AC output/DC input x 100.")),
       tf(L("Pass if DC-to-AC efficiency meets configured load-specific minimum; use engineering-approved threshold, default linked to efficiency_min_pct="), F("efficiency_min_pct", "0"), L(" percent if no separate value exists.")),
       "DC-to-AC efficiency worksheet.", []),
    mr("Internal FAT", "UPS-INT-017", "Battery runtime estimate accuracy", "Internal FAT / runtime estimate", "Battery-backed UPS", "Internal FAT",
       tf(L("At configured load, record predicted runtime from LCD/GUI/SNMP, remove input power, and measure actual runtime to shutdown/end point.")),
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
       tf(L("Instrument critical components and operate to thermal steady state. Calculate margin = component max rated temp - (measured temp + (UPS max ambient - test ambient)).")),
       tf(L("Pass if every critical component is below rating and calculated thermal margin >="), F("thermal_margin_min_c", "0"), L(" deg C.")),
       "Thermal map, component rating table, margin calculation.", []),
    mr("Internal FAT", "UPS-INT-021", "Worst-case steady-state thermal test", "Internal FAT / thermal worst case", "All UPS", "Internal FAT",
       tf(L("Configure low line "), F("input_voltage_low_v", "0.0"), L(" V, 100 percent load "), F("output_power_w", "0"), L(" W, battery charging enabled, and worst-case airflow/orientation. Operate to thermal steady state.")),
       tf(L("Pass if all critical components remain below max rated temperature with margin >="), F("thermal_margin_min_c", "0"), L(" deg C and no unexpected thermal protection trip occurs.")),
       "Worst-case thermal data and airflow/orientation record.", []),
    mr("Internal FAT", "UPS-INT-022", "LCD display logic and functional check", "Internal FAT / local HMI", "UPS with LCD/display", "Internal FAT",
       tf(L("Exercise every LCD screen/menu/status/alarm page and verify pixel/segment test, icons, units, scaling, value updates, alarms, and setting confirmation/lockout logic.")),
       tf(L("Pass if all screens/icons/values/units/menu logic are correct and measured displayed values meet the governing measurement tolerance.")),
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
       tf(L("Force or simulate each configured alarm/status condition by approved safe methods and verify LED/LCD, relay contact, serial GUI, SNMP status/trap, and event log behavior.")),
       tf(L("Pass if each alarm/status asserts within <="), F("alarm_response_time_s", "0.0"), L(" s, maps to correct message/contact/OID/trap, logs correctly, and clears correctly.")),
       "Alarm matrix, interface captures, clear/reset evidence.", []),
]


MATRIX_ROWS: List[MatrixRow] = STANDARD_ROWS + INTERNAL_ROWS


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
   TestEquipmentItem("TE-017", "Communication interface tools", "UPS-24765-037; UPS-INT-001; UPS-INT-014; UPS-INT-022 through UPS-INT-025", "Serial, SNMP, BMS, relay/discrete tools", "Record software version, adapter ID, and configuration file."),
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
    InspectionItem("Size/weight", "INS-SIZE-001", "UPS-24765-002", "UPS width", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed width including protrusions required for operation/installation.")), tf(L("PASS if measured width <="), F("max_width_in", "0.0"), L(" in.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-002", "UPS-24765-002", "UPS depth", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed depth including connectors, handles, strain reliefs, and required guards.")), tf(L("PASS if measured depth <="), F("max_depth_in", "0.0"), L(" in.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-003", "UPS-24765-002", "UPS height", "Req 3.3.3.1; Method 4.6.1", tf(L("Measure UPS maximum installed height including feet, rails, covers, and lift features.")), tf(L("PASS if measured height <="), F("max_height_in", "0.0"), L(" in.")), [M24765]),
    InspectionItem("Size/weight", "INS-SIZE-004", "UPS-24765-002", "UPS-only weight", "Req 3.3.3.1; Method 4.6.1", tf(L("Weigh UPS without external battery module using calibrated scale; record scale ID and tare method.")), tf(L("PASS if UPS-only weight <="), F("max_ups_only_weight_lb", "0.0"), L(" lb.")), [M24765]),
   InspectionItem("Size/weight", "INS-SIZE-005", "UPS-24765-002", "UPS+battery weight", "Req 3.3.3.1; Method 4.6.1", tf(L("Weigh UPS plus required battery module/string using calibrated scale.")), tf(L("PASS if combined weight <="), F("max_ups_battery_weight_lb", "0.0"), L(" lb.")), [M24765]),
   InspectionItem("Size/weight", "INS-SIZE-006", "UPS-24765-002", "Center of gravity", "Req 3.3.3.1; Method 4.6.1", tf(L("Determine CoG using approved weighing/fixture method for transport/install configuration.")), tf(L("PASS if CoG is within configured envelope: X "), F("cog_x_min_in", "0.0"), L(" to "), F("cog_x_max_in", "0.0"), L(" in, Y "), F("cog_y_min_in", "0.0"), L(" to "), F("cog_y_max_in", "0.0"), L(" in, Z "), F("cog_z_min_in", "0.0"), L(" to "), F("cog_z_max_in", "0.0"), L(" in.")), [M24765]),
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


HANDOFF_SHEETS: List[HandoffSheet] = [
    HandoffSheet("README", "Workbook purpose, source table, color legend, build/change notes.", "Purpose, sources, legend, generated row counts, change log."),
    HandoffSheet("Configuration Inputs", "Editable configuration inputs and named ranges for formulas.", "Parameter key, label, value/formula, unit, source, comment."),
   HandoffSheet("Test Equipment", "Equipment, calibration, asset, and certificate tracking for instruments used during validation.", "Equipment ID, type, manufacturer, model, serial number, calibration dates/status, range/accuracy, used-by IDs, certificate/evidence file."),
    HandoffSheet("Test Matrix", "Standards and internal FAT matrix with formula-driven procedures and criteria.", "ID, source, applies, Procedure (Setpoints), Pass/Fail (Numeric), evidence, result."),
    HandoffSheet("Inspection Checklist", "Granular mechanical, size/weight, enclosure, and lithium safeguard inspections.", "Item ID, parent ID, inspection item, procedure, criteria, photo, result, initials."),
    HandoffSheet("Threshold Calculations", "Formula-driven derived limits and load setpoints.", "Threshold, value formula, unit, used by rows."),
    HandoffSheet("Evidence and Results", "Measurement and objective-evidence capture rows.", "ID, operating mode, subsystem under stress, required gates, measured value, lower/upper limit, margin, calibration status, result, evidence link, reviewer."),
    HandoffSheet("Source Traceability", "Source linkage for each generated row.", "ID, source reference, local PDF/file links, extraction status."),
    HandoffSheet("Open Items", "Known scope decisions and gaps.", "Item, why, proposed resolution, owner, disposition."),
]


OPEN_ITEMS: List[OpenItem] = [
    OpenItem("External referenced standards with non-digitized limits", "MIL-S-901/MIL-DTL-901, MIL-STD-461, MIL-STD-810, MIL-STD-167-1, MIL-STD-1474, and MIL-STD-740-2 contain detailed procedures/curves outside the extracted numeric scope.", "Cite referenced reports now; digitize numeric curves or procedures only when those standards are brought into scope."),
    OpenItem("MIL-STD-1399 graphical current/inrush curves", "Figures 22-27 are curve-based and not represented as numeric lookup tables yet.", "Attach current/inrush reports or add digitized curve lookup tables in a later iteration."),
    OpenItem("Source revision closure for UL 1778 and MIL-STD-1399-300-1", "Technician execution requires explicit record of official current revision versus contract baseline.", "Record official source check date, revision used, variance disposition, and engineering approval before release."),
    OpenItem("PDC efficiency conflict", "FM00038L estimated efficiency is below the default MIL-DTL 90 percent criterion.", "Keep efficiency_min_pct editable and reconcile with contract/PDC before final pass/fail use."),
    OpenItem("Lithium battery product data", "FM00038L is lead acid; lithium rows need actual cell, BMS, charger, and safety data package values.", "Keep lithium rows gated by battery_chemistry and populate SDP-specific inputs when available."),
    OpenItem("Thermal critical component list", "Component ratings and sensor locations are product-specific.", "Add product component table with max rated temperatures and required margins."),
    OpenItem("SNMP/RFC 1628 product map", "Supported OIDs and scaling vary by firmware/options.", "Create an OID map with required/optional status, scaling, unit, and trap behavior."),
    OpenItem("UL 60950-1 derived row applicability", "Rows derived from legacy UL 60950-1 content must align with current UL 1778 certification basis or RD plan.", "Record NRTL test-plan disposition for each UL-legacy-derived row before technician execution."),
]


def source_doc_lookup() -> Dict[str, SourceDocument]:
    return {doc.file_name: doc for doc in SOURCE_DOCUMENTS}
