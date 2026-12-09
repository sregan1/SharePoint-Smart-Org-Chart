import { IOrgNode } from './GraphService';
import { downloadBlob } from './PdfExportService';

/* ── Chart image export (SVG / PNG) ──────────────────────────────────────────
   Drawn from the tree data rather than the live DOM: no photos (initials only),
   a simple top-down layout, and nothing that taints a canvas. */

const BOX_W = 168;
const BOX_H = 56;
const GAP_X = 16;
const GAP_Y = 36;
const PAD = 24;

// A PNG bigger than this exceeds what browsers can allocate for a canvas
const MAX_SIDE_PX = 16000;
const MAX_AREA_PX = 100_000_000;

interface IPlaced { node: IOrgNode; x: number; y: number; w: number }

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function clip(s: string, max: number): string {
  return s.length > max ? s.slice(0, max - 1) + '…' : s;
}

/** Lays the visible (expanded) tree out top-down; returns boxes plus connector paths. */
function layout(root: IOrgNode): { boxes: IPlaced[]; links: string[]; width: number; height: number } {
  const boxes: IPlaced[] = [];
  const links: string[] = [];
  let maxX = 0;
  let maxY = 0;

  // Iterative width pass so a very deep chain can't overflow the stack
  const widths = new Map<IOrgNode, number>();
  const order: IOrgNode[] = [];
  const stack: IOrgNode[] = [root];
  while (stack.length) {
    const n = stack.pop() as IOrgNode;
    order.push(n);
    if (n.isExpanded) n.directReports.forEach(c => stack.push(c));
  }
  for (let i = order.length - 1; i >= 0; i--) {
    const n = order[i];
    const kids = n.isExpanded ? n.directReports : [];
    const w = kids.length
      ? Math.max(BOX_W, kids.reduce((s, c) => s + (widths.get(c) as number), 0) + GAP_X * (kids.length - 1))
      : BOX_W;
    widths.set(n, w);
  }

  const place = (n: IOrgNode, left: number, depth: number, parent?: IPlaced): void => {
    const w = widths.get(n) as number;
    const y = depth * (BOX_H + GAP_Y);
    const box: IPlaced = { node: n, x: left + (w - BOX_W) / 2, y, w };
    boxes.push(box);
    maxX = Math.max(maxX, box.x + BOX_W);
    maxY = Math.max(maxY, y + BOX_H);
    if (parent) {
      const px = parent.x + BOX_W / 2;
      const cx = box.x + BOX_W / 2;
      const midY = parent.y + BOX_H + GAP_Y / 2;
      links.push(`M${px},${parent.y + BOX_H} V${midY} H${cx} V${y}`);
    }
    if (n.isExpanded && n.directReports.length) {
      let cursor = left;
      n.directReports.forEach(c => {
        place(c, cursor, depth + 1, box);
        cursor += (widths.get(c) as number) + GAP_X;
      });
    }
  };
  place(root, 0, 0);
  return { boxes, links, width: maxX + PAD * 2, height: maxY + PAD * 2 };
}

export interface IChartImage { svg: string; width: number; height: number }

export function buildChartSvg(root: IOrgNode, accent = '#0f6cbd'): IChartImage {
  const { boxes, links, width, height } = layout(root);
  const parts: string[] = [];
  parts.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" font-family="Segoe UI, Arial, sans-serif">`);
  parts.push(`<rect width="100%" height="100%" fill="#ffffff"/>`);
  parts.push(`<g transform="translate(${PAD},${PAD})" fill="none" stroke="#b6bfca" stroke-width="1.5">`);
  links.forEach(d => parts.push(`<path d="${d}"/>`));
  parts.push('</g>');
  parts.push(`<g transform="translate(${PAD},${PAD})">`);
  boxes.forEach(({ node, x, y }) => {
    const u = node.user;
    const sub = [u.jobTitle, u.department].filter(Boolean).join(' · ');
    parts.push(`<g transform="translate(${x},${y})">`);
    parts.push(`<rect width="${BOX_W}" height="${BOX_H}" rx="6" fill="#ffffff" stroke="#d1d7de"/>`);
    parts.push(`<rect width="4" height="${BOX_H}" rx="2" fill="${esc(accent)}"/>`);
    parts.push(`<text x="14" y="23" font-size="12" font-weight="600" fill="#1f2933">${esc(clip(u.displayName || '', 24))}</text>`);
    if (sub) parts.push(`<text x="14" y="41" font-size="10" fill="#52606d">${esc(clip(sub, 30))}</text>`);
    parts.push('</g>');
  });
  parts.push('</g></svg>');
  return { svg: parts.join(''), width, height };
}

export function exportOrgChartToSvg(root: IOrgNode, accent?: string): void {
  const { svg } = buildChartSvg(root, accent);
  downloadBlob(svg, 'org-chart.svg', 'image/svg+xml;charset=utf-8');
}

/** Renders the SVG onto a canvas; resolves false when the image couldn't be produced. */
export function exportOrgChartToPng(root: IOrgNode, accent?: string): Promise<boolean> {
  const { svg, width, height } = buildChartSvg(root, accent);
  const scale = Math.min(2, MAX_SIDE_PX / Math.max(width, height), Math.sqrt(MAX_AREA_PX / (width * height)));
  return new Promise<boolean>(resolve => {
    const url = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml;charset=utf-8' }));
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.floor(width * scale));
        canvas.height = Math.max(1, Math.floor(height * scale));
        const ctx = canvas.getContext('2d');
        if (!ctx) { resolve(false); return; }
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        canvas.toBlob(blob => {
          if (blob) downloadBlob(blob, 'org-chart.png', 'image/png');
          resolve(!!blob);
        }, 'image/png');
      } catch { resolve(false); } finally { URL.revokeObjectURL(url); }
    };
    img.onerror = () => { URL.revokeObjectURL(url); resolve(false); };
    img.src = url;
  });
}
