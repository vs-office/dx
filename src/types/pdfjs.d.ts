// The pdf.js worker is inlined into the webview bundle as a string (webpack asset/source)
// and turned into a same-origin blob worker at runtime, so no cross-origin request is ever made.
declare module 'pdfjs-dist/build/pdf.worker.min.mjs' {
    const source: string;
    export default source;
}

declare module 'pdfjs-dist/web/pdf_viewer.mjs' {
    export interface PdfEventPayload {
        pageNumber?: number;
        scale?: number;
        state?: number;
        mode?: number;
        matchesCount?: { current: number; total: number };
    }

    export class EventBus {
        on(eventName: string, listener: (event: PdfEventPayload) => void): void;
        dispatch(eventName: string, data: Record<string, unknown>): void;
    }

    export class PDFLinkService {
        constructor(options: { eventBus: EventBus; externalLinkTarget: number });
        setViewer(viewer: PDFViewer): void;
        setDocument(pdfDocument: import('pdfjs-dist').PDFDocumentProxy | null, baseUrl?: string | null): void;
    }

    export class PDFFindController {
        constructor(options: { eventBus: EventBus; linkService: PDFLinkService });
    }

    export interface PDFViewerOptions {
        container: HTMLDivElement;
        viewer: HTMLDivElement;
        eventBus: EventBus;
        linkService: PDFLinkService;
        findController: PDFFindController;
        textLayerMode: number;
        annotationMode: number;
        annotationEditorMode: number;
        annotationEditorHighlightColors: string;
        enableHighlightFloatingButton: boolean;
        removePageBorders: boolean;
    }

    export class PDFViewer {
        constructor(options: PDFViewerOptions);
        currentPageNumber: number;
        currentScale: number;
        currentScaleValue: string | number;
        pagesRotation: number;
        annotationEditorMode: number | { mode: number };
        previousPage(): void;
        nextPage(): void;
        setDocument(pdfDocument: import('pdfjs-dist').PDFDocumentProxy | null): void;
    }

    export const FindState: {
        readonly FOUND: number;
        readonly NOT_FOUND: number;
        readonly WRAPPED: number;
        readonly PENDING: number;
    };

    export const LinkTarget: {
        readonly NONE: number;
        readonly SELF: number;
        readonly BLANK: number;
        readonly PARENT: number;
        readonly TOP: number;
    };
}

declare module 'pdfjs-dist' {
    export interface PDFAnnotationStorage {
        onSetModified: (() => void) | null;
        setValue(key: string, value: Record<string, unknown>): void;
    }

    export interface PDFDocumentProxy {
        readonly numPages: number;
        readonly annotationStorage: PDFAnnotationStorage;
        saveDocument(): Promise<Uint8Array>;
        destroy(): Promise<void>;
    }

    export interface PDFDocumentLoadingTask {
        readonly promise: Promise<PDFDocumentProxy>;
        onPassword: ((updatePassword: (password: string) => void, reason: number) => void) | null;
        destroy(): Promise<void>;
    }

    export interface DocumentInitParameters {
        data: Uint8Array;
        cMapUrl?: string;
        cMapPacked?: boolean;
        standardFontDataUrl?: string;
        useWorkerFetch?: boolean;
        isEvalSupported?: boolean;
        enableXfa?: boolean;
    }

    export const AnnotationEditorType: {
        readonly NONE: number;
        readonly HIGHLIGHT: number;
        readonly FREETEXT: number;
        readonly INK: number;
    };

    export const AnnotationMode: {
        readonly DISABLE: number;
        readonly ENABLE: number;
        readonly ENABLE_FORMS: number;
        readonly ENABLE_STORAGE: number;
    };

    export const PasswordResponses: {
        readonly NEED_PASSWORD: number;
        readonly INCORRECT_PASSWORD: number;
    };

    export const GlobalWorkerOptions: {
        workerPort: Worker | null;
        workerSrc: string;
    };

    export function getDocument(src: DocumentInitParameters): PDFDocumentLoadingTask;
}
