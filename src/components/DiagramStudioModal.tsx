import { useEffect, useRef, useState } from 'react';
import {
  GitBranch,
  Square,
  Diamond,
  Circle,
  Database,
  FileText,
  Cloud,
  Link2,
  Trash2,
  Download,
  FilePlus2,
  Presentation,
  X,
} from 'lucide-react';
import {
  createDiagramTemplate,
  serializeDiagramToSvg,
  snapToGrid,
  svgStringToDataUrl,
  type DiagramDocument,
  type DiagramNode,
  type DiagramNodeShape,
  type DiagramTemplateId,
} from '../utils/diagramEngine';

interface DiagramStudioModalProps {
  isOpen: boolean;
  onClose: () => void;
  onInsertIntoWord: (title: string, svgDataUrl: string) => void;
  onInsertIntoSlides: (title: string, svgDataUrl: string, summaryBullets: string) => void;
}

const SHAPE_PALETTE: Array<{
  shape: DiagramNodeShape;
  label: string;
  fill: string;
  stroke: string;
  icon: typeof Square;
}> = [
  { shape: 'process', label: 'Процесс', fill: '#EFF6FF', stroke: '#185ABD', icon: Square },
  { shape: 'decision', label: 'Решение', fill: '#FEF3C7', stroke: '#D97706', icon: Diamond },
  { shape: 'terminator', label: 'Старт / Финиш', fill: '#ECFDF5', stroke: '#107C41', icon: Circle },
  { shape: 'database', label: 'База данных', fill: '#F8FAFC', stroke: '#334155', icon: Database },
  { shape: 'document', label: 'Документ', fill: '#FFF7ED', stroke: '#C43E1C', icon: FileText },
  { shape: 'cloud', label: 'Сервис / Сеть', fill: '#F0F9FF', stroke: '#0284C7', icon: Cloud },
];

const ACCENT_SWATCHES = [
  { fill: '#EFF6FF', stroke: '#185ABD', textColor: '#0F172A', name: 'Word Синий' },
  { fill: '#ECFDF5', stroke: '#107C41', textColor: '#0F172A', name: 'Excel Зелёный' },
  { fill: '#FFF7ED', stroke: '#C43E1C', textColor: '#0F172A', name: 'Slides Оранжевый' },
  { fill: '#FEF3C7', stroke: '#D97706', textColor: '#0F172A', name: 'Янтарный' },
  { fill: '#F8FAFC', stroke: '#334155', textColor: '#0F172A', name: 'Графит' },
  { fill: '#185ABD', stroke: '#1E40AF', textColor: '#FFFFFF', name: 'Акцент Синий' },
];

export function DiagramStudioModal({
  isOpen,
  onClose,
  onInsertIntoWord,
  onInsertIntoSlides,
}: DiagramStudioModalProps) {
  const [diagram, setDiagram] = useState<DiagramDocument>(() => createDiagramTemplate('bpmn'));
  const [selectedNodeId, setSelectedNodeId] = useState<string | null>('n1');
  const [connectMode, setConnectMode] = useState<boolean>(false);
  const [connectFromId, setConnectFromId] = useState<string | null>(null);
  const [dragState, setDragState] = useState<{
    nodeId: string;
    offsetX: number;
    offsetY: number;
  } | null>(null);
  const svgRef = useRef<SVGSVGElement | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (connectMode) {
          setConnectMode(false);
          setConnectFromId(null);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isOpen, onClose, connectMode]);

  if (!isOpen) return null;

  const selectedNode = diagram.nodes.find((n) => n.id === selectedNodeId) || null;
  const nodeMap = new Map(diagram.nodes.map((n) => [n.id, n]));

  const addNode = (shape: DiagramNodeShape, fill: string, stroke: string, label: string) => {
    const id = `n-${Date.now().toString(36)}`;
    const count = diagram.nodes.length;
    const newNode: DiagramNode = {
      id,
      shape,
      label,
      subtitle: 'Описание',
      x: snapToGrid(120 + (count % 4) * 140),
      y: snapToGrid(80 + Math.floor(count / 4) * 110),
      width: shape === 'decision' ? 140 : 165,
      height: shape === 'decision' ? 88 : 66,
      fill,
      stroke,
      textColor: '#0F172A',
    };
    setDiagram((prev) => ({ ...prev, nodes: [...prev.nodes, newNode] }));
    setSelectedNodeId(id);
  };

  const updateSelectedNode = (patch: Partial<DiagramNode>) => {
    if (!selectedNodeId) return;
    setDiagram((prev) => ({
      ...prev,
      nodes: prev.nodes.map((n) => (n.id === selectedNodeId ? { ...n, ...patch } : n)),
    }));
  };

  const deleteSelectedNode = () => {
    if (!selectedNodeId) return;
    setDiagram((prev) => ({
      ...prev,
      nodes: prev.nodes.filter((n) => n.id !== selectedNodeId),
      edges: prev.edges.filter((e) => e.from !== selectedNodeId && e.to !== selectedNodeId),
    }));
    setSelectedNodeId(null);
  };

  const handleLoadTemplate = (id: DiagramTemplateId) => {
    const next = createDiagramTemplate(id);
    setDiagram(next);
    setSelectedNodeId(next.nodes[0]?.id || null);
    setConnectMode(false);
    setConnectFromId(null);
  };

  const getSvgCoords = (clientX: number, clientY: number) => {
    const svg = svgRef.current;
    if (!svg) return { x: 0, y: 0 };
    const rect = svg.getBoundingClientRect();
    const scaleX = 860 / rect.width;
    const scaleY = 460 / rect.height;
    return {
      x: (clientX - rect.left) * scaleX,
      y: (clientY - rect.top) * scaleY,
    };
  };

  const handleNodePointerDown = (e: React.PointerEvent, node: DiagramNode) => {
    e.stopPropagation();
    if (connectMode) {
      if (!connectFromId) {
        setConnectFromId(node.id);
      } else if (connectFromId !== node.id) {
        const exists = diagram.edges.some(
          (ed) => ed.from === connectFromId && ed.to === node.id
        );
        if (!exists) {
          setDiagram((prev) => ({
            ...prev,
            edges: [
              ...prev.edges,
              { id: `e-${Date.now().toString(36)}`, from: connectFromId, to: node.id, label: '' },
            ],
          }));
        }
        setConnectFromId(null);
        setConnectMode(false);
      }
      return;
    }

    setSelectedNodeId(node.id);
    const pt = getSvgCoords(e.clientX, e.clientY);
    setDragState({
      nodeId: node.id,
      offsetX: pt.x - node.x,
      offsetY: pt.y - node.y,
    });
  };

  const handleCanvasPointerMove = (e: React.PointerEvent) => {
    if (!dragState) return;
    const pt = getSvgCoords(e.clientX, e.clientY);
    const nextX = Math.max(10, Math.min(690, snapToGrid(pt.x - dragState.offsetX, 10)));
    const nextY = Math.max(10, Math.min(380, snapToGrid(pt.y - dragState.offsetY, 10)));
    setDiagram((prev) => ({
      ...prev,
      nodes: prev.nodes.map((n) =>
        n.id === dragState.nodeId ? { ...n, x: nextX, y: nextY } : n
      ),
    }));
  };

  const handleExportSvg = () => {
    const svg = serializeDiagramToSvg(diagram);
    const blob = new Blob([svg], { type: 'image/svg+xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${diagram.title.replace(/[^\wа-яё-]+/gi, '_') || 'OmniDiagram'}.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleInsertWord = () => {
    const svg = serializeDiagramToSvg(diagram);
    onInsertIntoWord(diagram.title, svgStringToDataUrl(svg));
    onClose();
  };

  const handleInsertSlides = () => {
    const svg = serializeDiagramToSvg(diagram);
    const summary = diagram.nodes
      .map((n) => `${n.label}${n.subtitle ? ` — ${n.subtitle}` : ''}`)
      .join('\n');
    onInsertIntoSlides(diagram.title, svgStringToDataUrl(svg), summary);
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 backdrop-blur-[2px] p-3 sm:p-5"
      role="dialog"
      aria-modal="true"
      aria-label="Студия векторных схем и блок-схем"
      onClick={onClose}
    >
      <div
        className="flex h-[90vh] w-full max-w-6xl flex-col overflow-hidden rounded-xl border border-[#D8DDE6] bg-white shadow-2xl dark:border-[#334155] dark:bg-[#0F172A]"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Top Bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] bg-[#F8FAFC] px-4 py-3 dark:border-[#1E293B] dark:bg-[#1E293B]">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="flex h-8 w-8 shrink-0 items-center justify-center rounded-lg bg-[#185ABD] text-white">
              <GitBranch className="h-4 w-4" aria-hidden="true" />
            </div>
            <input
              type="text"
              value={diagram.title}
              onChange={(e) => setDiagram((prev) => ({ ...prev, title: e.target.value }))}
              aria-label="Название схемы"
              className="w-60 sm:w-80 rounded border border-transparent bg-transparent px-1.5 py-0.5 text-sm font-bold text-[#0F172A] hover:border-[#CBD5E1] focus:border-[#185ABD] focus:bg-white focus:outline-none dark:text-[#F8FAFC] dark:hover:border-[#475569] dark:focus:bg-[#0F172A]"
            />
          </div>

          <div className="flex items-center gap-1.5 flex-wrap">
            <button
              type="button"
              onClick={() => {
                setConnectMode((v) => !v);
                setConnectFromId(null);
              }}
              className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1.5 text-xs font-semibold transition-colors ${
                connectMode
                  ? 'bg-[#D97706] text-white'
                  : 'border border-[#CBD5E1] bg-white text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]'
              }`}
            >
              <Link2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{connectMode ? (connectFromId ? 'Выберите целевой узел' : 'Выберите 1-й узел') : 'Соединить стрелкой'}</span>
            </button>

            <button
              type="button"
              onClick={handleExportSvg}
              className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-medium text-[#1E2430] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>.SVG</span>
            </button>

            <button
              type="button"
              onClick={handleInsertWord}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#144A9C]"
            >
              <FilePlus2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Вставить в Word</span>
            </button>

            <button
              type="button"
              onClick={handleInsertSlides}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#C43E1C] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#A63315]"
            >
              <Presentation className="h-3.5 w-3.5" aria-hidden="true" />
              <span>В слайд PowerPoint</span>
            </button>

            <button
              type="button"
              onClick={onClose}
              aria-label="Закрыть студию схем"
              className="rounded-md p-1.5 text-[#64748B] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#334155]"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Workspace 3-Column Body */}
        <div className="flex flex-1 min-h-0 flex-col md:flex-row overflow-hidden">
          {/* Left Palette */}
          <div className="w-full md:w-52 shrink-0 border-b md:border-b-0 md:border-r border-[#E2E8F0] bg-[#F8FAFC] p-3 overflow-y-auto dark:border-[#1E293B] dark:bg-[#111827]">
            <div className="text-[11px] font-semibold uppercase tracking-wide text-[#64748B] dark:text-[#94A3B8] mb-2">
              Фигуры BPMN / Visio
            </div>
            <div className="grid grid-cols-3 md:grid-cols-1 gap-1.5 mb-4">
              {SHAPE_PALETTE.map(({ shape, label, fill, stroke, icon: Icon }) => (
                <button
                  key={shape}
                  type="button"
                  onClick={() => addNode(shape, fill, stroke, label)}
                  className="flex items-center gap-2 rounded-md border border-[#E2E8F0] bg-white px-2.5 py-2 text-left text-xs font-medium text-[#1E2430] hover:border-[#185ABD] hover:bg-[#EFF6FF] dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#E2E8F0] dark:hover:border-[#60A5FA]"
                >
                  <Icon className="h-3.5 w-3.5 shrink-0" style={{ color: stroke }} aria-hidden="true" />
                  <span className="truncate">{label}</span>
                </button>
              ))}
            </div>

            <div className="text-[11px] font-semibold uppercase tracking-wide text-[#64748B] dark:text-[#94A3B8] mb-2">
              Готовые шаблоны
            </div>
            <div className="grid grid-cols-2 md:grid-cols-1 gap-1.5">
              {(
                [
                  ['bpmn', 'Процесс BPMN'],
                  ['architecture', 'Архитектура'],
                  ['orgchart', 'Оргструктура'],
                  ['mindmap', 'Интеллект-карта'],
                ] as const
              ).map(([tplId, tplName]) => (
                <button
                  key={tplId}
                  type="button"
                  onClick={() => handleLoadTemplate(tplId)}
                  className="rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1.5 text-left text-xs font-medium text-[#334155] hover:bg-[#F1F5F9] dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#CBD5E1] dark:hover:bg-[#334155]"
                >
                  {tplName}
                </button>
              ))}
            </div>
          </div>

          {/* Center Interactive SVG Canvas */}
          <div
            className="flex-1 overflow-auto bg-[#F1F5F9] p-4 flex items-center justify-center dark:bg-[#0B1120]"
            onPointerUp={() => setDragState(null)}
            onPointerLeave={() => setDragState(null)}
          >
            <svg
              ref={svgRef}
              viewBox="0 0 860 460"
              className="w-full max-w-[860px] aspect-[860/460] rounded-lg border border-[#CBD5E1] bg-white shadow-sm select-none dark:border-[#334155]"
              onPointerMove={handleCanvasPointerMove}
              onClick={() => setSelectedNodeId(null)}
            >
              <defs>
                <pattern id="studio-grid" width="20" height="20" patternUnits="userSpaceOnUse">
                  <circle cx="1" cy="1" r="1" fill="#CBD5E1" />
                </pattern>
                <marker
                  id="studio-arrow"
                  viewBox="0 0 10 10"
                  refX="9"
                  refY="5"
                  markerWidth="7"
                  markerHeight="7"
                  orient="auto-start-reverse"
                >
                  <path d="M 0 1 L 10 5 L 0 9 z" fill="#64748B" />
                </marker>
              </defs>
              <rect x="0" y="0" width="860" height="460" fill="url(#studio-grid)" />

              {/* Edges */}
              {diagram.edges.map((edge) => {
                const a = nodeMap.get(edge.from);
                const b = nodeMap.get(edge.to);
                if (!a || !b) return null;
                const ax = a.x + a.width / 2;
                const ay = a.y + a.height / 2;
                const bx = b.x + b.width / 2;
                const by = b.y + b.height / 2;
                const horiz = Math.abs(bx - ax) >= Math.abs(by - ay);
                const x1 = horiz ? (bx >= ax ? a.x + a.width : a.x) : ax;
                const y1 = horiz ? ay : by >= ay ? a.y + a.height : a.y;
                const x2 = horiz ? (bx >= ax ? b.x : b.x + b.width) : bx;
                const y2 = horiz ? by : by >= ay ? b.y : b.y + b.height;
                const mx = (x1 + x2) / 2;
                const my = (y1 + y2) / 2;
                return (
                  <g key={edge.id}>
                    <path
                      d={`M ${x1} ${y1} C ${mx} ${y1}, ${mx} ${y2}, ${x2} ${y2}`}
                      fill="none"
                      stroke="#64748B"
                      strokeWidth={2}
                      strokeDasharray={edge.dashed ? '5 4' : undefined}
                      markerEnd="url(#studio-arrow)"
                    />
                    {edge.label && (
                      <g>
                        <rect
                          x={mx - 34}
                          y={my - 10}
                          width={68}
                          height={19}
                          rx={4}
                          fill="#FFFFFF"
                          stroke="#E2E8F0"
                        />
                        <text
                          x={mx}
                          y={my + 3}
                          textAnchor="middle"
                          fontSize={10}
                          fontWeight={600}
                          fill="#475569"
                        >
                          {edge.label}
                        </text>
                      </g>
                    )}
                  </g>
                );
              })}

              {/* Nodes */}
              {diagram.nodes.map((node) => {
                const isSelected = node.id === selectedNodeId;
                const isSource = node.id === connectFromId;
                const cx = node.x + node.width / 2;
                const cy = node.y + node.height / 2;
                return (
                  <g
                    key={node.id}
                    onPointerDown={(e) => handleNodePointerDown(e, node)}
                    onClick={(e) => e.stopPropagation()}
                    className="cursor-grab active:cursor-grabbing"
                  >
                    {node.shape === 'decision' ? (
                      <polygon
                        points={`${cx},${node.y} ${node.x + node.width},${cy} ${cx},${node.y + node.height} ${node.x},${cy}`}
                        fill={node.fill}
                        stroke={isSource ? '#D97706' : node.stroke}
                        strokeWidth={isSelected || isSource ? 3 : 2}
                        strokeLinejoin="round"
                      />
                    ) : node.shape === 'database' ? (
                      <>
                        <path
                          d={`M ${node.x} ${node.y + 10} L ${node.x} ${node.y + node.height - 10} A ${node.width / 2} 10 0 0 0 ${node.x + node.width} ${node.y + node.height - 10} L ${node.x + node.width} ${node.y + 10} Z`}
                          fill={node.fill}
                          stroke={isSource ? '#D97706' : node.stroke}
                          strokeWidth={isSelected || isSource ? 3 : 2}
                        />
                        <ellipse
                          cx={cx}
                          cy={node.y + 10}
                          rx={node.width / 2}
                          ry={10}
                          fill={node.fill}
                          stroke={isSource ? '#D97706' : node.stroke}
                          strokeWidth={isSelected || isSource ? 3 : 2}
                        />
                      </>
                    ) : node.shape === 'document' ? (
                      <path
                        d={`M ${node.x} ${node.y} H ${node.x + node.width} V ${node.y + node.height - 9} Q ${node.x + node.width * 0.75} ${node.y + node.height - 20}, ${cx} ${node.y + node.height - 9} T ${node.x} ${node.y + node.height - 9} Z`}
                        fill={node.fill}
                        stroke={isSource ? '#D97706' : node.stroke}
                        strokeWidth={isSelected || isSource ? 3 : 2}
                      />
                    ) : (
                      <rect
                        x={node.x}
                        y={node.y}
                        width={node.width}
                        height={node.height}
                        rx={node.shape === 'terminator' ? Math.round(node.height / 2) : node.shape === 'cloud' ? 18 : 8}
                        fill={node.fill}
                        stroke={isSource ? '#D97706' : node.stroke}
                        strokeWidth={isSelected || isSource ? 3 : 2}
                        strokeDasharray={node.shape === 'cloud' ? '6 3' : undefined}
                      />
                    )}
                    <text
                      x={cx}
                      y={node.subtitle ? cy - 3 : cy + 4}
                      textAnchor="middle"
                      fontSize={12.5}
                      fontWeight={700}
                      fill={node.textColor}
                      pointerEvents="none"
                    >
                      {node.label}
                    </text>
                    {node.subtitle && (
                      <text
                        x={cx}
                        y={cy + 14}
                        textAnchor="middle"
                        fontSize={10.5}
                        fill={node.textColor === '#FFFFFF' ? '#DBEAFE' : '#64748B'}
                        pointerEvents="none"
                      >
                        {node.subtitle}
                      </text>
                    )}
                  </g>
                );
              })}
            </svg>
          </div>

          {/* Right Inspector */}
          <div className="w-full md:w-60 shrink-0 border-t md:border-t-0 md:border-l border-[#E2E8F0] bg-[#F8FAFC] p-3 overflow-y-auto dark:border-[#1E293B] dark:bg-[#111827]">
            <div className="text-[11px] font-semibold uppercase tracking-wide text-[#64748B] dark:text-[#94A3B8] mb-2">
              Свойства узла
            </div>
            {selectedNode ? (
              <div className="space-y-3">
                <div>
                  <label className="block text-[11px] font-medium text-[#475569] dark:text-[#94A3B8] mb-1">
                    Заголовок
                  </label>
                  <input
                    type="text"
                    value={selectedNode.label}
                    onChange={(e) => updateSelectedNode({ label: e.target.value })}
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-[#475569] dark:text-[#94A3B8] mb-1">
                    Подпись
                  </label>
                  <input
                    type="text"
                    value={selectedNode.subtitle || ''}
                    onChange={(e) => updateSelectedNode({ subtitle: e.target.value })}
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F8FAFC]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-medium text-[#475569] dark:text-[#94A3B8] mb-1">
                    Цвет блока
                  </label>
                  <div className="grid grid-cols-6 gap-1.5">
                    {ACCENT_SWATCHES.map((sw) => (
                      <button
                        key={sw.name}
                        type="button"
                        title={sw.name}
                        aria-label={sw.name}
                        onClick={() =>
                          updateSelectedNode({
                            fill: sw.fill,
                            stroke: sw.stroke,
                            textColor: sw.textColor,
                          })
                        }
                        className="h-6 w-6 rounded border-2"
                        style={{ backgroundColor: sw.fill, borderColor: sw.stroke }}
                      />
                    ))}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={deleteSelectedNode}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-md border border-[#FECACA] bg-[#FEF2F2] px-3 py-1.5 text-xs font-semibold text-[#B91C1C] hover:bg-[#FEE2E2] dark:border-[#7F1D1D] dark:bg-[#450A0A]/40 dark:text-[#FCA5A5]"
                >
                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Удалить узел</span>
                </button>
              </div>
            ) : (
              <p className="text-xs text-[#64748B] dark:text-[#94A3B8]">
                Кликните по фигуре на холсте, чтобы перетащить её, изменить текст или цвет.
              </p>
            )}

            <div className="mt-5 border-t border-[#E2E8F0] pt-3 dark:border-[#1E293B]">
              <div className="text-[11px] font-semibold text-[#475569] dark:text-[#94A3B8] mb-1.5">
                Связи ({diagram.edges.length})
              </div>
              <div className="space-y-1">
                {diagram.edges.map((ed) => (
                  <div
                    key={ed.id}
                    className="flex items-center justify-between gap-1 rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] dark:border-[#334155] dark:bg-[#1E293B]"
                  >
                    <span className="truncate text-[#334155] dark:text-[#CBD5E1]">
                      {nodeMap.get(ed.from)?.label || ed.from} → {nodeMap.get(ed.to)?.label || ed.to}
                    </span>
                    <button
                      type="button"
                      aria-label="Удалить связь"
                      onClick={() =>
                        setDiagram((prev) => ({
                          ...prev,
                          edges: prev.edges.filter((x) => x.id !== ed.id),
                        }))
                      }
                      className="text-[#94A3B8] hover:text-[#DC2626]"
                    >
                      <X className="h-3 w-3" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
