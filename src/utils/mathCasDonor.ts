import {
  derivative,
  evaluate,
  format,
  parse,
  simplify,
} from 'mathjs';

export type MathCasMode = 'evaluate' | 'simplify' | 'derivative';

export interface MathCasResult {
  ok: boolean;
  mode: MathCasMode;
  expression: string;
  resultText: string;
  latex: string;
  error?: string;
}

export interface MathCasPreset {
  id: string;
  label: string;
  mode: MathCasMode;
  expression: string;
  variable?: string;
}

export const MATH_CAS_PRESETS: MathCasPreset[] = [
  {
    id: 'det',
    label: 'Определитель матрицы 3×3',
    mode: 'evaluate',
    expression: 'det([[4, 2, 1], [0, 3, -1], [2, 1, 5]])',
  },
  {
    id: 'deriv',
    label: 'Производная d/dx',
    mode: 'derivative',
    expression: '3*x^3 - 5*x^2 + 2*x - 7',
    variable: 'x',
  },
  {
    id: 'simplify',
    label: 'Упростить алгебру',
    mode: 'simplify',
    expression: '2*x + 3*x + (4*y - y) + 10/2',
  },
  {
    id: 'units',
    label: 'Конвертация единиц',
    mode: 'evaluate',
    expression: '120 km/h to m/s',
  },
  {
    id: 'complex',
    label: 'Комплексные числа',
    mode: 'evaluate',
    expression: '(3 + 4i) * (2 - 5i)',
  },
  {
    id: 'lusolve',
    label: 'Система уравнений (Ax = b)',
    mode: 'evaluate',
    expression: 'lusolve([[2, 1], [1, -1]], [5, 1])',
  },
];

/**
 * Scientific CAS / Symbolic Algebra, Matrices, Units & LaTeX solver powered by open-source `mathjs`.
 */
export function solveMathCasExpression(
  rawExpression: string,
  mode: MathCasMode = 'evaluate',
  variable = 'x'
): MathCasResult {
  const expr = rawExpression.trim();
  if (!expr) {
    return {
      ok: false,
      mode,
      expression: '',
      resultText: '',
      latex: '',
      error: 'Введите математическое выражение.',
    };
  }

  try {
    if (mode === 'derivative') {
      const v = variable.trim() || 'x';
      const node = derivative(expr, v);
      const resultText = node.toString();
      const inputTex = parse(expr).toTex();
      const outTex = node.toTex();
      return {
        ok: true,
        mode,
        expression: expr,
        resultText,
        latex: `\\frac{d}{d${v}}\\left(${inputTex}\\right) = ${outTex}`,
      };
    }

    if (mode === 'simplify') {
      const node = simplify(expr);
      const resultText = node.toString();
      const inputTex = parse(expr).toTex();
      const outTex = node.toTex();
      return {
        ok: true,
        mode,
        expression: expr,
        resultText,
        latex: `${inputTex} = ${outTex}`,
      };
    }

    const evaluated = evaluate(expr);
    const resultText = format(evaluated, { precision: 8 });
    let inputTex = expr;
    try {
      inputTex = parse(expr).toTex();
    } catch {
      inputTex = expr.replace(/\\/g, '');
    }
    let outTex = resultText;
    try {
      outTex = parse(resultText).toTex();
    } catch {
      outTex = `\\text{${resultText.replace(/[{}]/g, '')}}`;
    }

    return {
      ok: true,
      mode,
      expression: expr,
      resultText,
      latex: `${inputTex} = ${outTex}`,
    };
  } catch (err) {
    return {
      ok: false,
      mode,
      expression: expr,
      resultText: '',
      latex: '',
      error: err instanceof Error ? err.message : 'Не удалось вычислить выражение.',
    };
  }
}
