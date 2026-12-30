/**
 * Pure Vector Flowchart & BPMN Diagram Engine (Visio / Draw.io class).
 * Supports interactive shapes, labeled directional connectors, executive templates,
 * grid snapping, and clean self-contained SVG export for Word and PowerPoint.
 */

export type DiagramNodeShape =
  | 'process'
  | 'decision'
  | 'terminator'
  | 'database'
  | 'document'
  | 'cloud';

export interface DiagramNode {
  id: string;
  shape: DiagramNodeShape;
  label: string;
  subtitle?: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fill: string;
  stroke: string;
  textColor: string;
}

export interface DiagramEdge {
  id: string;
  from: string;
  to: string;
  label?: string;
  dashed?: boolean;
}

export interface DiagramDocument {
  title: string;
  nodes: DiagramNode[];
  edges: DiagramEdge[];
}

export type DiagramTemplateId = 'bpmn' | 'architecture' | 'orgchart' | 'mindmap';

export function snapToGrid(value: number, step = 10): number {
  return Math.round(value / step) * step;
}

export function createDiagramTemplate(templateId: DiagramTemplateId): DiagramDocument {
  if (templateId === 'architecture') {
    return {
      title: 'Архитектура OmniOffice (Rust + Tauri v2)',
      nodes: [
        {
          id: 'n1',
          shape: 'terminator',
          label: 'WebView UI',
          subtitle: 'React 19 + Fluent',
          x: 60,
          y: 160,
          width: 160,
          height: 68,
          fill: '#EFF6FF',
          stroke: '#185ABD',
          textColor: '#0F172A',
        },
        {
          id: 'n2',
          shape: 'process',
          label: 'Ядро Rust',
          subtitle: 'Tauri v2 IPC',
          x: 290,
          y: 160,
          width: 170,
          height: 68,
          fill: '#ECFDF5',
          stroke: '#107C41',
          textColor: '#0F172A',
        },
        {
          id: 'n3',
          shape: 'document',
          label: 'OpenXML / Excel',
          subtitle: 'calamine + xlsxwriter',
          x: 540,
          y: 60,
          width: 175,
          height: 68,
          fill: '#FFF7ED',
          stroke: '#C43E1C',
          textColor: '#0F172A',
        },
        {
          id: 'n4',
          shape: 'database',
          label: 'Сейф AES-256',
          subtitle: 'Локальный диск',
          x: 540,
          y: 165,
          width: 175,
          height: 68,
          fill: '#F8FAFC',
          stroke: '#334155',
          textColor: '#0F172A',
        },
        {
          id: 'n5',
          shape: 'cloud',
          label: 'QR / WebDAV',
          subtitle: 'Синхронизация P2P',
          x: 540,
          y: 270,
          width: 175,
          height: 68,
          fill: '#F0F9FF',
          stroke: '#0284C7',
          textColor: '#0F172A',
        },
      ],
      edges: [
        { id: 'e1', from: 'n1', to: 'n2', label: 'IPC' },
        { id: 'e2', from: 'n2', to: 'n3', label: '.docx/.xlsx' },
        { id: 'e3', from: 'n2', to: 'n4', label: 'Шифрование' },
        { id: 'e4', from: 'n2', to: 'n5', label: 'Yjs CRDT', dashed: true },
      ],
    };
  }

  if (templateId === 'orgchart') {
    return {
      title: 'Организационная структура проекта',
      nodes: [
        {
          id: 'n1',
          shape: 'terminator',
          label: 'Руководитель проекта',
          subtitle: 'Стратегия и релизы',
          x: 290,
          y: 40,
          width: 200,
          height: 66,
          fill: '#EFF6FF',
          stroke: '#185ABD',
          textColor: '#0F172A',
        },
        {
          id: 'n2',
          shape: 'process',
          label: 'Разработка Rust/UI',
          subtitle: 'Word · Excel · Slides',
          x: 50,
          y: 180,
          width: 190,
          height: 66,
          fill: '#ECFDF5',
          stroke: '#107C41',
          textColor: '#0F172A',
        },
        {
          id: 'n3',
          shape: 'process',
          label: 'ИИ и Голос',
          subtitle: 'Whisper · Copilot',
          x: 295,
          y: 180,
          width: 190,
          height: 66,
          fill: '#FFF7ED',
          stroke: '#C43E1C',
          textColor: '#0F172A',
        },
        {
          id: 'n4',
          shape: 'process',
          label: 'Качество и CI/CD',
          subtitle: 'Windows · Android',
          x: 540,
          y: 180,
          width: 190,
          height: 66,
          fill: '#F8FAFC',
          stroke: '#475569',
          textColor: '#0F172A',
        },
      ],
      edges: [
        { id: 'e1', from: 'n1', to: 'n2' },
        { id: 'e2', from: 'n1', to: 'n3' },
        { id: 'e3', from: 'n1', to: 'n4' },
      ],
    };
  }

  if (templateId === 'mindmap') {
    return {
      title: 'Карта развития продукта (Q3)',
      nodes: [
        {
          id: 'n1',
          shape: 'terminator',
          label: 'OmniOffice v2.1',
          subtitle: 'Фокус квартала',
          x: 300,
          y: 155,
          width: 180,
          height: 70,
          fill: '#185ABD',
          stroke: '#1E40AF',
          textColor: '#FFFFFF',
        },
        {
          id: 'n2',
          shape: 'process',
          label: 'Оффлайн-автономность',
          subtitle: 'Whisper + nspell',
          x: 50,
          y: 50,
          width: 180,
          height: 62,
          fill: '#EFF6FF',
          stroke: '#185ABD',
          textColor: '#0F172A',
        },
        {
          id: 'n3',
          shape: 'process',
          label: 'Нативные релизы',
          subtitle: 'Windows .exe + APK',
          x: 550,
          y: 50,
          width: 180,
          height: 62,
          fill: '#ECFDF5',
          stroke: '#107C41',
          textColor: '#0F172A',
        },
        {
          id: 'n4',
          shape: 'process',
          label: 'Векторные схемы',
          subtitle: 'BPMN / Visio → SVG',
          x: 50,
          y: 265,
          width: 180,
          height: 62,
          fill: '#FFF7ED',
          stroke: '#C43E1C',
          textColor: '#0F172A',
        },
        {
          id: 'n5',
          shape: 'cloud',
          label: 'Синхронизация',
          subtitle: 'QR Wi-Fi + WebDAV',
          x: 550,
          y: 265,
          width: 180,
          height: 62,
          fill: '#F0F9FF',
          stroke: '#0284C7',
          textColor: '#0F172A',
        },
      ],
      edges: [
        { id: 'e1', from: 'n1', to: 'n2' },
        { id: 'e2', from: 'n1', to: 'n3' },
        { id: 'e3', from: 'n1', to: 'n4' },
        { id: 'e4', from: 'n1', to: 'n5' },
      ],
    };
  }

  // Default: BPMN Business Process
  return {
    title: 'Бизнес-процесс согласования договора (BPMN)',
    nodes: [
      {
        id: 'n1',
        shape: 'terminator',
        label: 'Заявка клиента',
        subtitle: 'Старт процесса',
        x: 40,
        y: 150,
        width: 150,
        height: 64,
        fill: '#EFF6FF',
        stroke: '#185ABD',
        textColor: '#0F172A',
      },
      {
        id: 'n2',
        shape: 'document',
        label: 'Проект договора',
        subtitle: 'OmniWord (.docx)',
        x: 240,
        y: 150,
        width: 155,
        height: 64,
        fill: '#FFFFFF',
        stroke: '#475569',
        textColor: '#0F172A',
      },
      {
        id: 'n3',
        shape: 'decision',
        label: 'Проверка ок?',
        subtitle: 'Аудит и ПДн',
        x: 450,
        y: 136,
        width: 140,
        height: 92,
        fill: '#FEF3C7',
        stroke: '#D97706',
        textColor: '#0F172A',
      },
      {
        id: 'n4',
        shape: 'terminator',
        label: 'Подпись и архив',
        subtitle: 'Сейф + Счёт НДС',
        x: 645,
        y: 150,
        width: 155,
        height: 64,
        fill: '#ECFDF5',
        stroke: '#107C41',
        textColor: '#0F172A',
      },
    ],
    edges: [
      { id: 'e1', from: 'n1', to: 'n2', label: 'Шаблон' },
      { id: 'e2', from: 'n2', to: 'n3', label: 'Инспектор' },
      { id: 'e3', from: 'n3', to: 'n4', label: 'Да' },
    ],
  };
}

function escapeXml(str: string): string {
  return (str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function computeAnchorPair(a: DiagramNode, b: DiagramNode): { x1: number; y1: number; x2: number; y2: number } {
  const ax = a.x + a.width / 2;
  const ay = a.y + a.height / 2;
  const bx = b.x + b.width / 2;
  const by = b.y + b.height / 2;
  const dx = bx - ax;
  const dy = by - ay;

  if (Math.abs(dx) >= Math.abs(dy)) {
    return dx >= 0
      ? { x1: a.x + a.width, y1: ay, x2: b.x, y2: by }
      : { x1: a.x, y1: ay, x2: b.x + b.width, y2: by };
  }
  return dy >= 0
    ? { x1: ax, y1: a.y + a.height, x2: bx, y2: b.y }
    : { x1: ax, y1: a.y, x2: bx, y2: b.y + b.height };
}

function renderNodeShapeSvg(node: DiagramNode): string {
  const { x, y, width: w, height: h, fill, stroke, shape } = node;
  if (shape === 'terminator') {
    const rx = Math.round(h / 2);
    return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${rx}" ry="${rx}" fill="${fill}" stroke="${stroke}" stroke-width="2" />`;
  }
  if (shape === 'decision') {
    const cx = x + w / 2;
    const cy = y + h / 2;
    return `<polygon points="${cx},${y} ${x + w},${cy} ${cx},${y + h} ${x},${cy}" fill="${fill}" stroke="${stroke}" stroke-width="2" stroke-linejoin="round" />`;
  }
  if (shape === 'database') {
    const ry = 10;
    return [
      `<path d="M ${x} ${y + ry} L ${x} ${y + h - ry} A ${w / 2} ${ry} 0 0 0 ${x + w} ${y + h - ry} L ${x + w} ${y + ry} Z" fill="${fill}" stroke="${stroke}" stroke-width="2" />`,
      `<ellipse cx="${x + w / 2}" cy="${y + ry}" rx="${w / 2}" ry="${ry}" fill="${fill}" stroke="${stroke}" stroke-width="2" />`,
    ].join('');
  }
  if (shape === 'document') {
    const wave = 9;
    return `<path d="M ${x} ${y} H ${x + w} V ${y + h - wave} Q ${x + w * 0.75} ${y + h - wave * 2.2}, ${x + w * 0.5} ${y + h - wave} T ${x} ${y + h - wave} Z" fill="${fill}" stroke="${stroke}" stroke-width="2" />`;
  }
  if (shape === 'cloud') {
    return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="18" ry="18" fill="${fill}" stroke="${stroke}" stroke-width="2" stroke-dasharray="6 3" />`;
  }
  return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="8" ry="8" fill="${fill}" stroke="${stroke}" stroke-width="2" />`;
}

/**
 * Serializes a DiagramDocument into a clean, self-contained vector SVG string
 * suitable for downloading (.svg) or embedding directly in Word (.docx/HTML) & PowerPoint.
 */
export function serializeDiagramToSvg(doc: DiagramDocument): string {
  const padding = 36;
  const maxX = doc.nodes.reduce((m, n) => Math.max(m, n.x + n.width), 760);
  const maxY = doc.nodes.reduce((m, n) => Math.max(m, n.y + n.height), 360);
  const width = Math.max(780, Math.ceil(maxX + padding));
  const height = Math.max(380, Math.ceil(maxY + padding + 24));

  const nodeMap = new Map(doc.nodes.map((n) => [n.id, n]));

  const edgesSvg = doc.edges
    .map((edge) => {
      const a = nodeMap.get(edge.from);
      const b = nodeMap.get(edge.to);
      if (!a || !b) return '';
      const { x1, y1, x2, y2 } = computeAnchorPair(a, b);
      const mx = (x1 + x2) / 2;
      const my = (y1 + y2) / 2;
      const d = `M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}`;
      const dash = edge.dashed ? ' stroke-dasharray="5 4"' : '';
      const labelSvg = edge.label
        ? `<rect x="${mx - 34}" y="${my - 10}" width="68" height="19" rx="4" fill="#FFFFFF" stroke="#E2E8F0" /><text x="${mx}" y="${my + 3}" text-anchor="middle" font-size="10" font-weight="600" fill="#475569">${escapeXml(edge.label)}</text>`
        : '';
      return `<g><path d="${d}" fill="none" stroke="#64748B" stroke-width="2"${dash} marker-end="url(#omni-arrow)" />${labelSvg}</g>`;
    })
    .join('\n  ');

  const nodesSvg = doc.nodes
    .map((node) => {
      const cx = node.x + node.width / 2;
      const cy = node.y + node.height / 2;
      const hasSub = Boolean(node.subtitle && node.subtitle.trim());
      const titleY = hasSub ? cy - 4 : cy + 4;
      const subSvg = hasSub
        ? `<text x="${cx}" y="${cy + 13}" text-anchor="middle" font-size="10.5" fill="${node.textColor === '#FFFFFF' ? '#DBEAFE' : '#64748B'}">${escapeXml(node.subtitle || '')}</text>`
        : '';
      return `<g>${renderNodeShapeSvg(node)}<text x="${cx}" y="${titleY}" text-anchor="middle" font-size="12.5" font-weight="700" fill="${node.textColor}">${escapeXml(node.label)}</text>${subSvg}</g>`;
    })
    .join('\n  ');

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" width="${width}" height="${height}" style="font-family: system-ui, -apple-system, 'Segoe UI', sans-serif; background:#FFFFFF;">
  <defs>
    <marker id="omni-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">
      <path d="M 0 1 L 10 5 L 0 9 z" fill="#64748B" />
    </marker>
  </defs>
  <rect x="0" y="0" width="${width}" height="${height}" fill="#FFFFFF" />
  <text x="24" y="24" font-size="13" font-weight="700" fill="#1E2430">${escapeXml(doc.title)}</text>
  ${edgesSvg}
  ${nodesSvg}
</svg>`;
}

export function svgStringToDataUrl(svg: string): string {
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}
