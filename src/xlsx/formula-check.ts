import { takesArguments } from './function-arguments';
import { displayFormula, tokenize } from './refs';

/** Excel's limits on 1 formula. */
export const MAX_FORMULA = 8192;
const MAX_STRING = 255;
const MAX_DEPTH = 64;
const MAX_ARGUMENTS = 255;

const UNREADABLE =
  'This formula isn’t complete, so Excel couldn’t read it. Check its brackets, commas, and quotation marks.';

export type Lexeme = { kind: 'value' | 'word' | 'function' | 'operator' | 'space'; text: string };

const PIECES: [RegExp, Lexeme['kind']][] = [
  [/\s+/y, 'space'],
  [/"(?:[^"]|"")*"/y, 'value'],
  // A lost reference keeps the sheet it was on.
  [/(?:(?:'(?:[^']|'')+'|(?:\[\d+\])?[\w.\u00C0-\uFFFF]+)!)?#(?:REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)/iy, 'value'],
  [/(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y, 'value'],
  [/<=|>=|<>|[-+*/^&=<>%#(){},;:@]/y, 'operator']
];

export function lex(formula: string): Lexeme[] | null {
  const out: Lexeme[] = [];
  for (const token of tokenize(formula)) {
    if (token.kind === 'function') out.push({ kind: 'function', text: token.text });
    else if (token.kind !== 'text') out.push({ kind: 'word', text: token.text });
    else {
      const { text } = token;
      for (let at = 0; at < text.length; ) {
        if (text[at] === '[') {
          // [@Price], [#Headers], and [1]!Name
          let depth = 0;
          let end = at;
          for (; end < text.length; end++) {
            if (text[end] === "'") end++;
            else if (text[end] === '[') depth++;
            else if (text[end] === ']' && --depth === 0) break;
          }
          if (end >= text.length) return null;
          at = end + 1;
          if (text[at] === '!') at++;
          else out.push({ kind: 'word', text: '[]' });
          continue;
        }
        const piece = PIECES.map(([regex, kind]) => {
          regex.lastIndex = at;
          return { kind, text: regex.exec(text)?.[0] ?? '' };
        }).find((p) => p.text);
        if (!piece) return null;
        out.push(piece);
        at += piece.text.length;
      }
    }
  }
  return out;
}

/**
 * What keeps Excel from reading a formula, or null. Which functions
 * exist doesn't matter: Excel opens a file with an unknown one.
 */
function check(formula: string): string | null {
  const all = lex(formula);
  if (!all) return UNREADABLE;
  let at = 0;
  let wrong = '';
  let depth = 0;
  const skip = () => {
    while (all[at]?.kind === 'space') at++;
  };
  const take = (texts: string): boolean => {
    skip();
    const next = all[at];
    if (next?.kind !== 'operator' || !texts.split(' ').includes(next.text)) return false;
    at++;
    return true;
  };
  /** How many arguments there are, or -1 when they aren't complete. */
  const list = (close: string): number => {
    if (take(close)) return 0;
    // Arguments may be empty, as in IF(A1,,2).
    for (let n = 1; ; n++) {
      skip();
      const next = all[at];
      const empty = next?.kind === 'operator' && (next.text === ',' || next.text === close);
      if (!empty && !expression()) return -1;
      if (take(close)) return n <= MAX_ARGUMENTS ? n : -1;
      if (!take(',')) return -1;
    }
  };
  const array = (): boolean => {
    for (;;) {
      while (take('+ -'));
      skip();
      const next = all[at++];
      if (next?.kind !== 'value' && !/^(true|false)$/i.test(next?.text ?? '')) return false;
      if (take('}')) return true;
      if (!take(', ;')) return false;
    }
  };
  const operand = (): boolean => {
    while (take('+ - @'));
    skip();
    const next = all[at];
    if (!next) return false;
    at++;
    if (next.kind === 'function') {
      if (!take('(') || ++depth > MAX_DEPTH) return false;
      const count = list(')');
      if (count < 0) return false;
      if (!takesArguments(next.text, count)) {
        wrong = next.text.toUpperCase();
        return false;
      }
      depth--;
    } else if (next.kind === 'operator') {
      if (next.text === '{') {
        if (!array()) return false;
      } else if (next.text !== '(' || list(')') < 1) return false;
    }
    for (;;) {
      if (all[at]?.text === '(' && all[at - 1]?.text === ')') {
        // A function that LAMBDA made, called at once
        at++;
        if (list(')') < 0) return false;
      } else if (!take('% #')) return true;
    }
  };
  const expression = (): boolean => {
    if (!operand()) return false;
    for (;;) {
      if (take('+ - * / ^ & = < > <= >= <> :')) {
        if (!operand()) return false;
        continue;
      }
      const spaced = all[at - 1]?.kind === 'space';
      const next = all[at];
      // A space between 2 references means where they cross.
      if (
        spaced &&
        all[at - 2]?.kind !== 'value' &&
        (next?.kind === 'word' || next?.kind === 'function' || next?.text === '(')
      ) {
        if (!operand()) return false;
        continue;
      }
      return true;
    }
  };
  const complete = expression();
  skip();
  if (complete && at === all.length) return null;
  return wrong
    ? `${wrong} has too few or too many values in its brackets, so Excel couldn’t read this formula.`
    : UNREADABLE;
}

/** Why Excel wouldn't take a formula, or null when it would. */
export function formulaProblem(formula: string): string | null {
  if (formula.length > MAX_FORMULA)
    return `This formula has ${formula.length.toLocaleString('en-US')} characters. Excel allows 8,192.`;
  const text = displayFormula(formula).replace(/^=/, '');
  for (const [string] of text.matchAll(/"(?:[^"]|"")*"/g))
    if (string.slice(1, -1).replace(/""/g, '"').length > MAX_STRING)
      return 'Excel allows 255 characters for a text inside a formula. Put it in a cell and refer to the cell.';
  return check(text);
}
