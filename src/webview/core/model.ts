// Shared document model types produced by both the DOCX and DOC readers and consumed by layout/render.

export type Align = 'left' | 'center' | 'right' | 'justify';

export interface RunImage {
    part: string;
    type?: string | undefined;
    width?: number | undefined;
    height?: number | undefined;
}

export interface RunFormat {
    b?: boolean | undefined;
    i?: boolean | undefined;
    u?: boolean | undefined;
    s?: boolean | undefined;
    sup?: boolean | undefined;
    sub?: boolean | undefined;
    caps?: boolean | undefined;
    smallCaps?: boolean | undefined;
    size?: number | undefined;
    color?: string | null | undefined;
    highlight?: string | null | undefined;
    font?: string | undefined;
    href?: string | undefined;
}

export interface Run extends RunFormat {
    text?: string | undefined;
    br?: boolean | undefined;
    atom?: boolean | undefined;
    note?: boolean | undefined;
    field?: 'page' | 'pages' | undefined;
    slot?: number | undefined;
    image?: RunImage | undefined;
}

export interface LineSpacing {
    factor?: number | undefined;
    pt?: number | undefined;
    atLeast?: boolean | undefined;
}

export interface ParagraphLayout {
    left?: number | undefined;
    right?: number | undefined;
    first?: number | undefined;
    before?: number | undefined;
    after?: number | undefined;
    line?: LineSpacing | undefined;
    shade?: string | undefined;
    contextual?: boolean | undefined;
    keepNext?: boolean | undefined;
    keepLines?: boolean | undefined;
    pageBreakBefore?: boolean | undefined;
    noWidow?: boolean | undefined;
    frame?: boolean | undefined;
}

export interface ListFormat {
    font?: string | undefined;
    size?: number | undefined;
    b?: boolean | undefined;
    i?: boolean | undefined;
    color?: string | null | undefined;
}

export interface ListInfo {
    level: number;
    marker?: string | undefined;
    ordered?: boolean | undefined;
    metricFont?: string | undefined;
    format?: ListFormat | undefined;
}

export interface ParagraphBlock {
    type: 'p';
    runs: Run[];
    id?: number | undefined;
    style?: string | undefined;
    sid?: string | undefined;
    align?: Align | undefined;
    indent?: number | undefined;
    list?: ListInfo | undefined;
    layout?: ParagraphLayout | undefined;
    pageBreakOnly?: boolean | undefined;
    markSize?: number | undefined;
    markFont?: string | undefined;
}

export interface TableCell {
    blocks: Block[];
    colspan?: number | undefined;
    rowspan?: number | undefined;
    fill?: string | undefined;
}

export interface TableBlock {
    type: 'table';
    rows: TableCell[][];
    grid?: number[] | undefined;
    borders?: boolean | undefined;
    headerRows?: number | undefined;
}

export interface BoxBlock {
    type: 'box';
    blocks: Block[];
    width?: number | undefined;
}

export interface PageBreakBlock {
    type: 'pagebreak';
}

export interface SectionBlock {
    type: 'section';
    newPage?: boolean | undefined;
}

export type Block = ParagraphBlock | TableBlock | BoxBlock | PageBreakBlock | SectionBlock;

export interface PageSpec {
    width: number;
    height: number;
    top: number;
    right: number;
    bottom: number;
    left: number;
    header?: number | undefined;
    footer?: number | undefined;
}

export interface SectionSpec {
    header: Record<string, Block[]>;
    footer: Record<string, Block[]>;
    page?: PageSpec | undefined;
    titlePg?: boolean | undefined;
    start?: number | undefined;
}

export interface FontSpec {
    family?: string | undefined;
    size?: number | undefined;
}

export interface DocModel {
    blocks: Block[];
    notes?: Block[] | undefined;
    page?: PageSpec | undefined;
    font?: FontSpec | undefined;
    sections?: SectionSpec[] | undefined;
    evenOdd?: boolean | undefined;
    feLayout?: boolean | undefined;
    tabStop?: number | undefined;
}

export interface DocxEditSegment {
    slot?: number | undefined;
    text: string;
}

export interface DocxEdit {
    p: number;
    segments: DocxEditSegment[];
}
