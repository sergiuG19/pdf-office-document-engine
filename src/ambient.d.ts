declare const process: {
  getBuiltinModule?: (name: string) => any;
  cwd: () => string;
};

declare const Buffer: {
  from(data: string, encoding?: string): Uint8Array;
};

declare module 'jspdf' {
  export class jsPDF {
    constructor(options?: { orientation?: 'p' | 'l'; unit?: string; format?: string | number[] });
    internal: { pageSize: { getWidth(): number; getHeight(): number } };
    addFileToVFS(fileName: string, data: string): void;
    addFont(fileName: string, fontName: string, fontStyle: string): void;
    setFont(fontName: string, fontStyle?: string): void;
    setFontSize(size: number): void;
    setTextColor(r: number, g?: number, b?: number): void;
    setFillColor(r: number, g: number, b: number): void;
    setDrawColor(r: number, g: number, b: number): void;
    rect(x: number, y: number, w: number, h: number, style?: string): void;
    line(x1: number, y1: number, x2: number, y2: number): void;
    splitTextToSize(text: string, maxWidth: number): string[];
    text(text: string | string[], x: number, y: number, options?: Record<string, unknown>): void;
    addPage(format?: string | number[], orientation?: 'p' | 'l'): void;
    getNumberOfPages(): number;
    setPage(pageNumber: number): void;
    output(type: 'blob'): Blob;
  }
}

declare module 'jspdf-autotable' {
  export default function autoTable(doc: unknown, options: Record<string, unknown>): void;
}
