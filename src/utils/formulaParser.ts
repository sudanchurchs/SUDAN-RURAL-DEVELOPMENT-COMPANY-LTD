/**
 * Safe recursive-descent arithmetic expression evaluator.
 * Supports +, -, *, /, parentheses, decimal numbers, and named numeric variables.
 * Never uses eval() or new Function().
 */

type Token =
  | { type: 'num'; value: number }
  | { type: 'ident'; name: string }
  | { type: 'op'; op: '+' | '-' | '*' | '/' | '(' | ')' };

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const src = expr.trim();

  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if ('+-*/()'.includes(ch)) {
      tokens.push({ type: 'op', op: ch as '+' | '-' | '*' | '/' | '(' | ')' });
      i++;
      continue;
    }
    if (ch === '%') {
      // Treat trailing % as divide by 100: e.g., 10% -> * 0.01
      tokens.push({ type: 'op', op: '*' });
      tokens.push({ type: 'num', value: 0.01 });
      i++;
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let start = i;
      while (i < src.length && /[0-9.]/.test(src[i])) i++;
      const value = Number(src.slice(start, i));
      if (!Number.isFinite(value)) {
        throw new Error(`قيمة رقمية غير صالحة في المعادلة: ${src.slice(start, i)}`);
      }
      tokens.push({ type: 'num', value });
      continue;
    }
    if (/[a-zA-Z_\u0600-\u06FF]/.test(ch)) {
      let start = i;
      while (i < src.length && /[a-zA-Z0-9_\u0600-\u06FF]/.test(src[i])) i++;
      tokens.push({ type: 'ident', name: src.slice(start, i) });
      continue;
    }
    // Skip unknown characters safely
    i++;
  }
  return tokens;
}

export function evaluateSafeFormula(formula: string, variables: Record<string, number>): number {
  if (!formula || !formula.trim()) return 0;

  let tokens: Token[];
  try {
    tokens = tokenize(formula);
  } catch {
    return 0;
  }
  if (tokens.length === 0) return 0;

  let pos = 0;

  const peek = (): Token | undefined => tokens[pos];
  const consume = (): Token | undefined => tokens[pos++];

  const parseExpression = (): number => {
    let left = parseTerm();
    while (true) {
      const tok = peek();
      if (tok && tok.type === 'op' && (tok.op === '+' || tok.op === '-')) {
        consume();
        const right = parseTerm();
        left = tok.op === '+' ? left + right : left - right;
      } else {
        break;
      }
    }
    return left;
  };

  const parseTerm = (): number => {
    let left = parseFactor();
    while (true) {
      const tok = peek();
      if (tok && tok.type === 'op' && (tok.op === '*' || tok.op === '/')) {
        consume();
        const right = parseFactor();
        if (tok.op === '/') {
          left = right === 0 ? 0 : left / right;
        } else {
          left = left * right;
        }
      } else {
        break;
      }
    }
    return left;
  };

  const parseFactor = (): number => {
    const tok = peek();
    if (!tok) return 0;

    if (tok.type === 'op' && (tok.op === '+' || tok.op === '-')) {
      consume();
      const val = parseFactor();
      return tok.op === '-' ? -val : val;
    }

    if (tok.type === 'op' && tok.op === '(') {
      consume();
      const val = parseExpression();
      const close = peek();
      if (close && close.type === 'op' && close.op === ')') {
        consume();
      }
      return val;
    }

    if (tok.type === 'num') {
      consume();
      return tok.value;
    }

    if (tok.type === 'ident') {
      consume();
      const v = variables[tok.name];
      if (typeof v === 'number' && Number.isFinite(v)) {
        return v;
      }
      // Case-insensitive lookup fallback
      const lower = tok.name.toLowerCase();
      for (const [k, val] of Object.entries(variables)) {
        if (k.toLowerCase() === lower && typeof val === 'number' && Number.isFinite(val)) {
          return val;
        }
      }
      return 0;
    }

    consume();
    return 0;
  };

  const result = parseExpression();
  return Number.isFinite(result) ? Math.round(result * 100) / 100 : 0;
}

/**
 * Arabic/English variable alias map so users can write formulas naturally in either language.
 */
export const FORMULA_ALIASES: Record<string, string> = {
  الأساسي: 'basic',
  الاساسي: 'basic',
  basic: 'basic',
  العلاوة: 'increment',
  increment: 'increment',
  الأساسي_بعد_العلاوة: 'basicAfterIncrement',
  الاساسي_بعد_العلاوة: 'basicAfterIncrement',
  basicAfterIncrement: 'basicAfterIncrement',
  الضيافة: 'hospitality',
  hospitality: 'hospitality',
  السكن: 'housing',
  housing: 'housing',
  المهنية: 'professional',
  professional: 'professional',
  الميل: 'mileage',
  mileage: 'mileage',
  غلاء_المعيشة: 'costOfLiving',
  costOfLiving: 'costOfLiving',
  المصاريف: 'expenses',
  expenses: 'expenses',
  الأطفال: 'childrenAllowance',
  الاطفال: 'childrenAllowance',
  childrenAllowance: 'childrenAllowance',
  العائلية: 'familyAllowance',
  familyAllowance: 'familyAllowance',
  الشهري: 'monthlyTotal',
  monthlyTotal: 'monthlyTotal',
  السنوي: 'annualTotal',
  annualTotal: 'annualTotal',
  اللبس: 'clothingAllowance',
  clothingAllowance: 'clothingAllowance',
  إضافية: 'extraAllowances',
  اضافية: 'extraAllowances',
  extraAllowances: 'extraAllowances',
};
