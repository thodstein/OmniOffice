import { useEffect, useRef, useState } from 'react';
import Konva from 'konva';
import { Circle, Download, Play, Square, Trash2, Type, X } from 'lucide-react';

interface SlidesKonvaCanvasModalProps {
  open: boolean;
  slideTitle: string;
  accentHex: string;
  onClose: () => void;
  onInsertPngToSlide?: (pngDataUrl: string) => void;
  onNotify: (msg: string) => void;
}

export function SlidesKonvaCanvasModal({
  open,
  slideTitle,
  accentHex,
  onClose,
  onInsertPngToSlide,
  onNotify,
}: SlidesKonvaCanvasModalProps) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const stageRef = useRef<Konva.Stage | null>(null);
  const layerRef = useRef<Konva.Layer | null>(null);
  const trRef = useRef<Konva.Transformer | null>(null);
  const [selectedName, setSelectedName] = useState<string>('');
  const [objectCount, setObjectCount] = useState<number>(3);
  const [animKind, setAnimKind] = useState<'fade' | 'slide' | 'zoom'>('zoom');

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  useEffect(() => {
    if (!open || !containerRef.current) return;
    const width = Math.min(820, containerRef.current.clientWidth || 760);
    const height = Math.round((width * 9) / 16);

    const stage = new Konva.Stage({
      container: containerRef.current,
      width,
      height,
    });
    const layer = new Konva.Layer();
    stage.add(layer);

    const bg = new Konva.Rect({
      x: 0,
      y: 0,
      width,
      height,
      fill: '#FFFFFF',
      listening: false,
    });
    layer.add(bg);

    const accentBar = new Konva.Rect({
      x: 0,
      y: 0,
      width: 14,
      height,
      fill: accentHex || '#C43E1C',
      draggable: false,
      listening: false,
    });
    layer.add(accentBar);

    const tr = new Konva.Transformer({
      rotateEnabled: true,
      enabledAnchors: ['top-left', 'top-right', 'bottom-left', 'bottom-right'],
    });
    layer.add(tr);

    const titleNode = new Konva.Text({
      x: 42,
      y: 36,
      text: slideTitle || 'Заголовок слайда (Konva)',
      fontSize: 26,
      fontStyle: 'bold',
      fontFamily: 'Plus Jakarta Sans, sans-serif',
      fill: '#1E2430',
      draggable: true,
      name: 'Заголовок',
    });

    const cardRect = new Konva.Rect({
      x: 42,
      y: 96,
      width: 240,
      height: 120,
      fill: '#EFF6FF',
      stroke: accentHex || '#185ABD',
      strokeWidth: 2,
      cornerRadius: 8,
      draggable: true,
      name: 'Карточка KPI',
    });

    const circleNode = new Konva.Circle({
      x: Math.round(width * 0.72),
      y: Math.round(height * 0.56),
      radius: 56,
      fill: accentHex || '#C43E1C',
      opacity: 0.85,
      draggable: true,
      name: 'Акцентный круг',
    });

    layer.add(titleNode, cardRect, circleNode);
    layer.draw();

    const attachSelection = (node: Konva.Node | null) => {
      if (!node || node === bg || node === accentBar) {
        tr.nodes([]);
        setSelectedName('');
      } else {
        tr.nodes([node]);
        setSelectedName(node.name() || node.getClassName());
      }
      layer.batchDraw();
    };

    stage.on('click tap', (e) => {
      if (e.target === stage) {
        attachSelection(null);
      } else {
        attachSelection(e.target);
      }
    });

    stageRef.current = stage;
    layerRef.current = layer;
    trRef.current = tr;
    setObjectCount(3);

    return () => {
      stage.destroy();
      stageRef.current = null;
      layerRef.current = null;
      trRef.current = null;
    };
  }, [open, slideTitle, accentHex]);

  if (!open) return null;

  const addShape = (kind: 'rect' | 'circle' | 'text') => {
    const layer = layerRef.current;
    const tr = trRef.current;
    if (!layer || !tr) return;
    let node: Konva.Shape;
    const offset = (objectCount % 6) * 18;
    if (kind === 'rect') {
      node = new Konva.Rect({
        x: 120 + offset,
        y: 120 + offset,
        width: 140,
        height: 84,
        fill: '#F0FDF4',
        stroke: '#107C41',
        strokeWidth: 2,
        cornerRadius: 6,
        draggable: true,
        name: `Прямоугольник ${objectCount + 1}`,
      });
    } else if (kind === 'circle') {
      node = new Konva.Circle({
        x: 260 + offset,
        y: 180 + offset,
        radius: 40,
        fill: '#185ABD',
        opacity: 0.85,
        draggable: true,
        name: `Круг ${objectCount + 1}`,
      });
    } else {
      node = new Konva.Text({
        x: 110 + offset,
        y: 220 + offset,
        text: 'Новый текстовый блок',
        fontSize: 18,
        fontFamily: 'Manrope, sans-serif',
        fill: '#1E2430',
        draggable: true,
        name: `Текст ${objectCount + 1}`,
      });
    }
    layer.add(node);
    tr.nodes([node]);
    setSelectedName(node.name());
    setObjectCount((n) => n + 1);
    layer.batchDraw();
  };

  const deleteSelected = () => {
    const tr = trRef.current;
    const layer = layerRef.current;
    if (!tr || !layer) return;
    const nodes = tr.nodes();
    if (nodes.length === 0) return;
    nodes.forEach((n) => n.destroy());
    tr.nodes([]);
    setSelectedName('');
    setObjectCount((n) => Math.max(0, n - nodes.length));
    layer.batchDraw();
  };

  const previewAnimation = () => {
    const layer = layerRef.current;
    const tr = trRef.current;
    if (!layer) return;
    const targets = tr && tr.nodes().length > 0 ? tr.nodes() : layer.getChildren().filter((n) => n.draggable());
    targets.forEach((node, idx) => {
      const origX = node.x();
      const origScaleX = node.scaleX();
      const origScaleY = node.scaleY();
      if (animKind === 'fade') {
        node.opacity(0);
        new Konva.Tween({ node, duration: 0.45, opacity: 1, easing: Konva.Easings.EaseOut }).play();
      } else if (animKind === 'slide') {
        node.x(origX - 60);
        new Konva.Tween({
          node,
          duration: 0.42 + idx * 0.06,
          x: origX,
          easing: Konva.Easings.EaseOut,
        }).play();
      } else {
        node.scale({ x: 0.65, y: 0.65 });
        new Konva.Tween({
          node,
          duration: 0.38,
          scaleX: origScaleX,
          scaleY: origScaleY,
          easing: Konva.Easings.BackEaseOut,
        }).play();
      }
    });
    onNotify(`Предпросмотр анимации «${animKind}» запущен.`);
  };

  const exportPng = () => {
    const stage = stageRef.current;
    const tr = trRef.current;
    if (!stage) return;
    tr?.nodes([]);
    stage.draw();
    const dataUrl = stage.toDataURL({ pixelRatio: 2 });
    if (onInsertPngToSlide) {
      onInsertPngToSlide(dataUrl);
    }
    const a = document.createElement('a');
    a.href = dataUrl;
    a.download = `OmniSlides_Konva_${Date.now()}.png`;
    a.click();
    onNotify('Векторная сцена Konva экспортирована в PNG (2x).');
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Свободный векторный холст и анимации (Konva)"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') onClose();
      }}
      className="fixed inset-0 z-50 flex items-end sm:items-center justify-center bg-black/50 p-0 sm:p-4"
    >
      <div className="flex max-h-[92vh] w-full max-w-4xl flex-col rounded-t-2xl sm:rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] shadow-xl">
        <div className="flex items-center justify-between border-b border-[#E2E5EC] dark:border-[#334155] px-5 py-3.5">
          <div>
            <h2 className="font-display text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
              Slides Studio — Свободный векторный холст и анимации (Konva)
            </h2>
            <p className="text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
              Перетаскивайте, вращайте и масштабируйте объекты · Выбрано: {selectedName || 'ничего'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Закрыть векторный холст"
            className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F3F4F6] dark:hover:bg-[#334155]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] px-4 py-2 text-xs">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => addShape('rect')}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 font-medium text-[#1E2430] dark:text-[#F1F5F9]"
            >
              <Square className="h-3.5 w-3.5 text-[#107C41]" /> Фигура
            </button>
            <button
              type="button"
              onClick={() => addShape('circle')}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 font-medium text-[#1E2430] dark:text-[#F1F5F9]"
            >
              <Circle className="h-3.5 w-3.5 text-[#185ABD]" /> Круг
            </button>
            <button
              type="button"
              onClick={() => addShape('text')}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1.5 font-medium text-[#1E2430] dark:text-[#F1F5F9]"
            >
              <Type className="h-3.5 w-3.5 text-[#C43E1C]" /> Текст
            </button>
            <button
              type="button"
              disabled={!selectedName}
              onClick={deleteSelected}
              className="inline-flex items-center gap-1 rounded border border-[#FECACA] dark:border-[#991B1B] bg-[#FEF2F2] dark:bg-[#450A0A]/50 px-2.5 py-1.5 font-medium text-[#B91C1C] dark:text-[#FCA5A5] disabled:opacity-40"
            >
              <Trash2 className="h-3.5 w-3.5" /> Удалить
            </button>
          </div>

          <div className="flex items-center gap-1.5">
            <select
              value={animKind}
              onChange={(e) => setAnimKind(e.target.value as typeof animKind)}
              aria-label="Тип анимации"
              className="rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2 py-1.5 text-xs text-[#1E2430] dark:text-[#F1F5F9]"
            >
              <option value="zoom">Масштаб (Zoom)</option>
              <option value="slide">Сдвиг (Slide)</option>
              <option value="fade">Появление (Fade)</option>
            </select>
            <button
              type="button"
              onClick={previewAnimation}
              className="inline-flex items-center gap-1 rounded bg-[#C43E1C] px-2.5 py-1.5 font-semibold text-white"
            >
              <Play className="h-3.5 w-3.5" /> Тест анимации
            </button>
            <button
              type="button"
              onClick={exportPng}
              className="inline-flex items-center gap-1 rounded bg-[#185ABD] px-2.5 py-1.5 font-semibold text-white"
            >
              <Download className="h-3.5 w-3.5" /> Экспорт PNG
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-auto bg-[#E2E8F0] dark:bg-[#0F172A] p-4 flex items-center justify-center">
          <div
            ref={containerRef}
            className="w-full max-w-[820px] rounded border border-[#CBD5E1] bg-white shadow-sm overflow-hidden"
          />
        </div>
      </div>
    </div>
  );
}
