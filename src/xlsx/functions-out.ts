import { displayFormula, tokenize } from './refs';

/** Functions Excel stores with a prefix, because older versions lack them. */
const FUTURE = new Set(
  `ACOT ACOTH ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ARRAYTOTEXT`.split(
    ' '
  )
);
const SHEET_FUNCTIONS = new Set(['FILTER', 'SORT', 'SORTBY', 'UNIQUE']);
const SPILLING = new Set(
  'FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY TEXTSPLIT VSTACK HSTACK TOCOL TOROW WRAPROWS WRAPCOLS TAKE DROP EXPAND CHOOSEROWS CHOOSECOLS BYROW BYCOL MAP SCAN MAKEARRAY MUNIT TRANSPOSE MMULT MINVERSE FREQUENCY LINEST LOGEST TREND GROWTH MODE.MULT'.split(
    ' '
  )
);

export const functionNames = (formula: string): string[] =>
  tokenize(formula).flatMap((t) =>
    t.kind === 'function' ? [t.text.toUpperCase()] : []
  );

export const canSpill = (formula: string) =>
  functionNames(formula).some((name) => SPILLING.has(name));

/** Names a LET or LAMBDA declares, which Excel stores with their own prefix. */
function declaredNames(formula: string): Set<string> {
  const names = new Set<string>();
  const stack: { name: string; argument: number; pending?: string }[] = [];
  let called = '';
  for (const token of tokenize(formula)) {
    if (token.kind === 'function') called = token.text.toUpperCase();
    else if (token.kind === 'name') {
      const top = stack[stack.length - 1];
      if (top) top.pending = token.text;
    } else if (token.kind === 'text') {
      const text = token.text.replace(/"(?:[^"]|"")*"/g, '');
      for (const ch of text) {
        const top = stack[stack.length - 1];
        if (ch === '(' || ch === '{') {
          stack.push({ name: called, argument: 0 });
          called = '';
        } else if (ch === ')' || ch === '}') stack.pop();
        else if (ch === ',') {
          if (!top) continue;
          if (
            top.pending &&
            (top.name === 'LAMBDA' ||
              (top.name === 'LET' && top.argument % 2 === 0))
          )
            names.add(top.pending.toUpperCase());
          top.argument++;
          top.pending = undefined;
        } else if (top && !/\s/.test(ch)) top.pending = undefined;
      }
    }
  }
  return names;
}

/** The formula as Excel stores it: no =, with prefixes for newer functions. */
export function storedFormula(formula: string): string {
  const text = displayFormula(formula).replace(/^=/, '');
  const names = /\b(LET|LAMBDA)\(/i.test(text)
    ? declaredNames(text)
    : new Set<string>();
  return tokenize(text)
    .map((token) => {
      if (token.kind === 'function') {
        const name = token.text.toUpperCase();
        if (names.has(name)) return `_xlpm.${token.text}`;
        if (!FUTURE.has(name)) return token.text;
        return `_xlfn.${SHEET_FUNCTIONS.has(name) ? '_xlws.' : ''}${name}`;
      }
      if (token.kind === 'name' && names.has(token.text.toUpperCase()))
        return `_xlpm.${token.text}`;
      return token.text;
    })
    .join('');
}
