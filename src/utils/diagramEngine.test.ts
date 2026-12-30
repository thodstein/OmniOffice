import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createDiagramTemplate,
  serializeDiagramToSvg,
  snapToGrid,
  svgStringToDataUrl,
} from './diagramEngine';

test('diagramEngine: creates all 4 templates and serializes valid vector SVG with nodes and edges', () => {
  for (const id of ['bpmn', 'architecture', 'orgchart', 'mindmap'] as const) {
    const doc = createDiagramTemplate(id);
    assert.ok(doc.nodes.length >= 4);
    assert.ok(doc.edges.length >= 3);

    const svg = serializeDiagramToSvg(doc);
    assert.ok(svg.startsWith('<svg '));
    assert.ok(svg.includes('marker-end="url(#omni-arrow)"'));
    assert.ok(svg.includes(doc.nodes[0].label));
    assert.ok(svgStringToDataUrl(svg).startsWith('data:image/svg+xml;charset=utf-8,'));
  }
});

test('diagramEngine: snapToGrid aligns arbitrary coordinates cleanly', () => {
  assert.equal(snapToGrid(43, 10), 40);
  assert.equal(snapToGrid(47, 10), 50);
  assert.equal(snapToGrid(125, 20), 120);
});
