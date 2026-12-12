"""8-field SlideCard, co-source SpeakerTrack, and discriminated VisualSpec schemas."""

from __future__ import annotations

from enum import StrEnum
from typing import Annotated, Literal

from pydantic import BaseModel, Field


class LayoutType(StrEnum):
    """Supported semantic consulting slide layouts (26+ empirical archetypes)."""

    COVER = "cover"
    AGENDA_TRACKER = "agenda_tracker"
    EXECUTIVE_SUMMARY = "executive_summary"
    SECTION_DIVIDER = "section_divider"
    CHART_LEFT_INSIGHT_RIGHT = "chart_left_insight_right"
    TWO_COLUMN_COMPARISON = "two_column_comparison"
    TABLE_ANALYSIS = "table_analysis"
    KPI_DASHBOARD = "kpi_dashboard"
    FRAMEWORK_DIAGRAM = "framework_diagram"
    PROCESS_CHEVRON = "process_chevron"
    QUOTE_CALLOUT = "quote_callout"
    ACTION_SUMMARY = "action_summary"
    # v0.2 McKinsey empirical archetypes
    HARVEY_BALL_TABLE = "harvey_ball_table"
    HEATMAP = "heatmap"
    BAR_TABLE = "bar_table"
    DUMBBELL = "dumbbell"
    MARIMEKKO = "marimekko"
    DONUT_GRID = "donut_grid"
    FROM_TO = "from_to"
    ISSUE_TREE = "issue_tree"
    CALCULATION_BRIDGE = "calculation_bridge"
    ESTIMATE_MODEL = "estimate_model"
    NUMBERED_LEVERS = "numbered_levers"
    CASE_EXAMPLE = "case_example"
    TIMELINE_ROADMAP = "timeline_roadmap"
    INITIATIVE_ONE_PAGER = "initiative_one_pager"


class ChartSeries(BaseModel):
    """Numeric data series embedded into native PowerPoint Excel chart workbooks."""

    name: str
    values: list[float]


class NativeChartSpec(BaseModel):
    """Specification for native OOXML c:chart rendering with embedded Excel data."""

    kind: Literal["chart"] = "chart"
    chart_type: Literal[
        "column_clustered",
        "column_stacked",
        "bar_clustered",
        "line",
        "scatter",
        "waterfall",
    ] = "column_clustered"
    title: str = ""
    categories: list[str] = Field(default_factory=list)
    series: list[ChartSeries] = Field(default_factory=list)
    x_values: list[float] = Field(default_factory=list)
    y_axis_title: str = ""
    x_axis_title: str = ""
    number_format: str = "#,##0"
    show_data_labels: bool = True
    takeaway_headline: str = ""
    takeaway_bullets: list[str] = Field(default_factory=list)


class NativeTableSpec(BaseModel):
    """Specification for styled native PowerPoint tables."""

    kind: Literal["table"] = "table"
    headers: list[str] = Field(min_length=1)
    rows: list[list[str]] = Field(default_factory=list)
    highlight_last_row: bool = False
    numeric_columns: list[int] = Field(default_factory=list)
    caption: str = ""


class KPIMetric(BaseModel):
    """Single KPI hero tile inside a KPI dashboard."""

    label: str
    value: str
    delta: str = ""
    is_positive: bool | None = None
    context: str = ""


class KPIGridSpec(BaseModel):
    """Specification for KPI hero cards plus optional executive takeaway."""

    kind: Literal["kpi_grid"] = "kpi_grid"
    metrics: list[KPIMetric] = Field(min_length=1, max_length=8)
    synthesis_bullets: list[str] = Field(default_factory=list)


class DiagramNode(BaseModel):
    """Node inside a strategic matrix, pyramid, timeline, or value chain."""

    title: str
    body: str = ""
    tag: str = ""


class FrameworkDiagramSpec(BaseModel):
    """Specification for structured consulting frameworks rendered as native shapes."""

    kind: Literal["framework"] = "framework"
    diagram_type: Literal["matrix_2x2", "pyramid", "timeline", "value_chain"] = "matrix_2x2"
    x_axis_label: str = ""
    y_axis_label: str = ""
    nodes: list[DiagramNode] = Field(min_length=2)


class TwoColumnSpec(BaseModel):
    """Specification for side-by-side comparison or structured pillar columns."""

    kind: Literal["two_column"] = "two_column"
    left_title: str
    left_bullets: list[str] = Field(default_factory=list)
    right_title: str
    right_bullets: list[str] = Field(default_factory=list)
    bottom_takeaway: str = ""


class ProcessFlowSpec(BaseModel):
    """Specification for chevron or linear process step diagrams."""

    kind: Literal["process_flow"] = "process_flow"
    steps: list[DiagramNode] = Field(min_length=2, max_length=7)
    bottom_callout: str = ""


class SVGVectorSpec(BaseModel):
    """Specification for controlled geometric SVG mapped into native OOXML shapes."""

    kind: Literal["svg_vector"] = "svg_vector"
    svg_markup: str = Field(min_length=1)
    caption: str = ""


class TextCardItem(BaseModel):
    """Structured card for executive summaries, covers, agendas, or action plans."""

    heading: str
    bullets: list[str] = Field(default_factory=list)
    owner: str = ""
    timeline: str = ""


class TextCardsSpec(BaseModel):
    """Specification for structured multi-card, quote, cover, or agenda slides."""

    kind: Literal["text_cards"] = "text_cards"
    subtitle: str = ""
    quote_text: str = ""
    quote_attribution: str = ""
    cards: list[TextCardItem] = Field(default_factory=list)


# --- v0.2 Empirical Consulting VisualSpecs ---


class HarveyRow(BaseModel):
    """Row in a Harvey-ball capability or vendor evaluation matrix."""

    label: str
    ratings: list[int] = Field(default_factory=list, description="0 (empty) to 4 (full circle).")
    metric_value: str = ""
    verdict: str = ""
    status: Literal["pass", "watch", "fail", "neutral"] = "neutral"
    highlight: bool = False


class HarveyTableSpec(BaseModel):
    """Harvey-ball comparison matrix with optional quantitative column and Verdict chips."""

    kind: Literal["harvey_table"] = "harvey_table"
    criteria_headers: list[str] = Field(min_length=1)
    metric_header: str = ""
    rows: list[HarveyRow] = Field(min_length=1)


class HeatmapRow(BaseModel):
    """Row in a rank-shaded quantitative scorecard heatmap."""

    label: str
    values: list[float]
    display_values: list[str] = Field(default_factory=list)
    is_benchmark: bool = False
    highlight: bool = False
    verdict_note: str = ""


class HeatmapSpec(BaseModel):
    """Quantitative scorecard shaded by per-column rank."""

    kind: Literal["heatmap"] = "heatmap"
    headers: list[str] = Field(min_length=1)
    rows: list[HeatmapRow] = Field(min_length=1)
    low_is_better_cols: list[int] = Field(default_factory=list)


class BarTableRow(BaseModel):
    """Row in a multi-measure aligned horizontal bar-table."""

    label: str
    values: list[float]
    display_values: list[str] = Field(default_factory=list)
    note: str = ""
    is_benchmark: bool = False
    highlight: bool = False


class BarTableSpec(BaseModel):
    """Aligned horizontal mini-bars across 2-4 measures per row."""

    kind: Literal["bar_table"] = "bar_table"
    label_header: str = "Segment"
    measure_headers: list[str] = Field(min_length=1)
    note_header: str = ""
    rows: list[BarTableRow] = Field(min_length=1)


class DumbbellRow(BaseModel):
    """Before/after or peer gap row on a shared axis."""

    label: str
    from_val: float
    to_val: float
    from_display: str = ""
    to_display: str = ""
    change_display: str = ""
    highlight: bool = False


class DumbbellSpec(BaseModel):
    """Dot-and-line gap chart comparing two states per row."""

    kind: Literal["dumbbell"] = "dumbbell"
    series_names: tuple[str, str] = ("Baseline", "Target")
    change_header: str = "Delta"
    unit: str = ""
    sort_by_gap: bool = True
    rows: list[DumbbellRow] = Field(min_length=1)


class MarimekkoColumn(BaseModel):
    """Variable-width stacked column in a Marimekko chart."""

    label: str
    width_value: float = Field(gt=0)
    segment_shares: list[float] = Field(min_length=1, description="Shares summing to ~100.")
    highlight_rows: list[int] = Field(default_factory=list)


class MarimekkoSpec(BaseModel):
    """Variable-width market/segment profit-pool Marimekko chart."""

    kind: Literal["marimekko"] = "marimekko"
    row_labels: list[str] = Field(min_length=1)
    width_label: str = "Market Size"
    columns: list[MarimekkoColumn] = Field(min_length=2)
    takeaway_bullets: list[str] = Field(default_factory=list)


class DonutItem(BaseModel):
    """Single donut share tile with driver explanation."""

    label: str
    share_pct: float = Field(ge=0.0, le=100.0)
    center_text: str = ""
    subtitle: str = ""
    drivers: list[str] = Field(default_factory=list)
    emphasis: bool = False


class DonutGridSpec(BaseModel):
    """1 to 4 native doughnut charts side-by-side."""

    kind: Literal["donut_grid"] = "donut_grid"
    items: list[DonutItem] = Field(min_length=1, max_length=4)


class FromToRow(BaseModel):
    """Single transformation row from legacy state to target state."""

    dimension: str = ""
    from_state: str
    to_state: str
    impact_note: str = ""


class FromToSpec(BaseModel):
    """Structured From -> To transformation table."""

    kind: Literal["from_to"] = "from_to"
    from_label: str = "Current State"
    to_label: str = "Target State"
    rows: list[FromToRow] = Field(min_length=2)


class IssueTreeNode(BaseModel):
    """Recursive MECE issue-tree node (up to 3 levels)."""

    label: str
    value: str = ""
    operator: str = ""
    highlight: bool = False
    children: list[IssueTreeNode] = Field(default_factory=list)


class IssueTreeSpec(BaseModel):
    """MECE driver or problem decomposition tree."""

    kind: Literal["issue_tree"] = "issue_tree"
    root: IssueTreeNode
    mece_note: str = ""


class EquationTerm(BaseModel):
    """Term card inside a calculation bridge equation."""

    label: str
    value: str
    op: str = ""
    is_result: bool = False


class CalculationBridgeSpec(BaseModel):
    """Step-by-step equation card strip + explicit assumptions block."""

    kind: Literal["calculation_bridge"] = "calculation_bridge"
    terms: list[EquationTerm] = Field(min_length=3, max_length=7)
    assumptions_header: str = "Key Modeling Assumptions"
    assumptions: list[str] = Field(default_factory=list)


class SensitivityDriver(BaseModel):
    """Sensitivity driver row with low/high output impacts."""

    label: str
    base_display: str
    basis: str = ""
    low_impact: float
    high_impact: float
    unit: str = ""


class EstimateModelSpec(BaseModel):
    """Driver sensitivity table paired with a horizontal tornado impact chart."""

    kind: Literal["estimate_model"] = "estimate_model"
    base_value: float
    result_label: str = "Baseline Output"
    unit: str = ""
    drivers: list[SensitivityDriver] = Field(min_length=2)


class LeverItem(BaseModel):
    """Numbered strategic lever with quantified impact."""

    code: str
    title: str
    description: str = ""
    impact: str = ""


class NumberedLeversSpec(BaseModel):
    """Numbered execution levers table with total impact footer."""

    kind: Literal["numbered_levers"] = "numbered_levers"
    headers: tuple[str, str, str] = ("Lever", "Action", "Estimated Impact")
    items: list[LeverItem] = Field(min_length=1)
    total_label: str = "Total Impact"
    total_value: str = ""


class CaseExampleSpec(BaseModel):
    """Structured Situation / Approach / Impact case study slide."""

    kind: Literal["case_example"] = "case_example"
    subject: str
    situation: list[str] = Field(min_length=1)
    approach: list[str] = Field(min_length=1)
    impact: list[str] = Field(min_length=1)


class TimelineBar(BaseModel):
    """Workstream duration bar across 1-based period indices."""

    workstream: str
    label: str
    start_period: int = Field(ge=0)
    end_period: int = Field(ge=0)
    emphasis: bool = False
    milestone_period: int | None = None


class TimelineRoadmapSpec(BaseModel):
    """Gantt-style execution timeline across discrete periods."""

    kind: Literal["timeline_roadmap"] = "timeline_roadmap"
    periods: list[str] = Field(min_length=2)
    bars: list[TimelineBar] = Field(min_length=1)


class InitiativeActionRow(BaseModel):
    """Single action row in an initiative one-pager."""

    workstream: str
    key_actions: str
    impact: str
    owner: str = ""
    timing: str = ""


class InitiativeOnePagerSpec(BaseModel):
    """Structured initiative charter showing aim, impact pill, actions, owners, and timing."""

    kind: Literal["initiative_one_pager"] = "initiative_one_pager"
    aim: str
    headline_impact: str
    rows: list[InitiativeActionRow] = Field(min_length=1)


VisualSpec = Annotated[
    NativeChartSpec
    | NativeTableSpec
    | KPIGridSpec
    | FrameworkDiagramSpec
    | TwoColumnSpec
    | ProcessFlowSpec
    | SVGVectorSpec
    | TextCardsSpec
    | HarveyTableSpec
    | HeatmapSpec
    | BarTableSpec
    | DumbbellSpec
    | MarimekkoSpec
    | DonutGridSpec
    | FromToSpec
    | IssueTreeSpec
    | CalculationBridgeSpec
    | EstimateModelSpec
    | NumberedLeversSpec
    | CaseExampleSpec
    | TimelineRoadmapSpec
    | InitiativeOnePagerSpec,
    Field(discriminator="kind"),
]


class SlideHierarchy(BaseModel):
    """Visual hierarchy metadata guiding layout emphasis and footnote provenance."""

    primary_focus: str = ""
    supporting_elements: list[str] = Field(default_factory=list)
    footnote: str = ""


class SpeakerTrack(BaseModel):
    """Co-source heterogeneous speaker delivery track written at Slide Card design time."""

    opening_hook: str = ""
    transition_from_prev: str = ""
    placement_rationales: str = Field(
        default="",
        description="Explicit rationale explaining why the visual/chart is shown and how to guide the audience.",
    )
    verbal_elaboration: str = ""
    timing_sec: int = Field(default=60, ge=10, le=900)
    anticipated_questions: list[str] = Field(default_factory=list)


class SlideCard(BaseModel):
    """8-field Slide Card paired with co-source SpeakerTrack."""

    slide_id: str = Field(min_length=1)
    kicker: str = ""
    goal: str = Field(min_length=1)
    action_title: str = Field(min_length=1)
    key_message: list[str] = Field(default_factory=list)
    evidence_ids: list[str] = Field(default_factory=list)
    data_point_ids: list[str] = Field(default_factory=list)
    modeled_assumptions: list[str] = Field(default_factory=list)
    has_placeholders: bool = False
    layout_type: LayoutType = LayoutType.EXECUTIVE_SUMMARY
    conclusion_device: Literal[
        "none",
        "takeaway_sidebar",
        "callout",
        "so_what_bar",
        "so_what_line",
    ] = "none"
    so_what_text: str = ""
    basis_strip: str = ""
    hierarchy: SlideHierarchy = Field(default_factory=SlideHierarchy)
    keywords: list[str] = Field(default_factory=list)
    visual_spec: VisualSpec
    design_notes: str = ""
    speaker_track: SpeakerTrack = Field(default_factory=SpeakerTrack)
