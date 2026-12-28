import { cellName, parseSqref, sqrefName, type Range } from './refs';
import type { StyleTable, StyleWriter } from './styles';
import type { CfRule, DvRule } from './types';
import { encodeAttr, encodeText, type XmlNode } from './xml';

/** Conditional formatting and validation, between Excel's XML and Univer. */

const NUMBER_OPS = new Set([
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual'
]);
const SIGN: Record<string, string> = {
  equal: '=',
  notEqual: '<>',
  greaterThan: '>',
  lessThan: '<',
  greaterThanOrEqual: '>=',
  lessThanOrEqual: '<='
};
/** Icon sets the editor can draw. */
const ICON_SETS = new Set([
  '3Arrows',
  '3ArrowsGray',
  '3Flags',
  '3TrafficLights1',
  '3TrafficLights2',
  '3Signs',
  '3Symbols',
  '3Symbols2',
  '4Arrows',
  '4ArrowsGray',
  '4RedToBlack',
  '4Rating',
  '4TrafficLights',
  '5Arrows',
  '5ArrowsGray',
  '5Rating',
  '5Quarters'
]);

const numeric = (text: string) =>
  text.trim() !== '' && !Number.isNaN(Number(text)) ? Number(text) : undefined;

const isOn = (value: string | undefined) => /^(1|true)$/.test(value ?? '');

type ValueConfig = { type: string; value?: number | string };

function threshold(node: XmlNode): ValueConfig {
  const type = node.get('type') ?? 'num';
  const value = node.get('val');
  if (type === 'min' || type === 'max') return { type };
  if (type === 'formula') return { type, value: `=${value ?? ''}` };
  const n = numeric(value ?? '');
  // A reference where a number was expected behaves as a formula.
  return n === undefined && value
    ? { type: 'formula', value: `=${value}` }
    : { type, value: n };
}

export function readCfRule(
  node: XmlNode,
  sqref: string,
  styles: StyleTable
): CfRule['rule'] | null {
  const formulas = node.elements('formula').map((f) => f.text);
  const dxf = node.get('dxfId');
  const style = dxf ? (styles.differential[Number(dxf)] ?? {}) : {};
  const ranges = parseSqref(sqref);
  const first = ranges[0]
    ? cellName(ranges[0].startRow, ranges[0].startColumn)
    : 'A1';
  const highlight = (subType: string, more: Partial<CfRule['rule']> = {}) => ({
    type: 'highlightCell',
    subType,
    style,
    ...more
  });
  const type = node.get('type');
  switch (type) {
    case 'cellIs': {
      const operator = node.get('operator') ?? 'equal';
      const numbers = formulas.map(numeric);
      if (
        numbers.length &&
        numbers.every((n) => n !== undefined) &&
        NUMBER_OPS.has(operator)
      )
        return highlight('number', {
          operator,
          value: /between/i.test(operator) ? numbers : numbers[0]
        });
      const [a = '""', b = '""'] = formulas;
      const formula = SIGN[operator]
        ? `${first}${SIGN[operator]}${a}`
        : operator === 'notBetween'
          ? `OR(${first}<${a},${first}>${b})`
          : `AND(${first}>=${a},${first}<=${b})`;
      return highlight('formula', { value: `=${formula}` });
    }
    case 'expression':
      return formulas[0]
        ? highlight('formula', { value: `=${formulas[0]}` })
        : null;
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith':
    case 'containsBlanks':
    case 'notContainsBlanks':
    case 'containsErrors':
    case 'notContainsErrors':
      return formulas[0]
        ? highlight('formula', { value: `=${formulas[0]}` })
        : highlight('text', {
            operator: node.get('operator') ?? type,
            value: node.get('text')
          });
    case 'timePeriod':
      return highlight('timePeriod', { operator: node.get('timePeriod') });
    case 'top10':
      return highlight('rank', {
        isBottom: isOn(node.get('bottom')),
        isPercent: isOn(node.get('percent')),
        value: Number(node.get('rank') ?? 10)
      });
    case 'aboveAverage': {
      const above = node.get('aboveAverage') !== '0';
      const equal = isOn(node.get('equalAverage'));
      return highlight('average', {
        operator: `${above ? 'greater' : 'less'}Than${equal ? 'OrEqual' : ''}`
      });
    }
    case 'duplicateValues':
    case 'uniqueValues':
      return highlight(type);
    case 'colorScale': {
      const scale = node.child('colorScale');
      const colors = scale?.elements('color') ?? [];
      return {
        type: 'colorScale',
        config: (scale?.elements('cfvo') ?? []).map((v, index) => ({
          index,
          color: styles.color(colors[index]) ?? '#FFFFFF',
          value: threshold(v)
        }))
      };
    }
    case 'dataBar': {
      const bar = node.child('dataBar');
      const [min, max] = bar?.elements('cfvo') ?? [];
      if (!min || !max) return null;
      return {
        type: 'dataBar',
        isShowValue: bar!.get('showValue') !== '0',
        config: {
          min: threshold(min),
          max: threshold(max),
          isGradient: true,
          positiveColor: styles.color(bar!.child('color')) ?? '#638EC6',
          nativeColor: '#FF0000'
        }
      };
    }
    case 'iconSet': {
      const set = node.child('iconSet');
      const values = set?.elements('cfvo') ?? [];
      const iconType = (set?.get('iconSet') ?? '3TrafficLights1').replace(
        /^3TrafficLights$/,
        '3TrafficLights1'
      );
      if (!ICON_SETS.has(iconType)) return null;
      const reverse = isOn(set?.get('reverse'));
      return {
        type: 'iconSet',
        isShowValue: set?.get('showValue') !== '0',
        config: values
          .map((v, i) => ({
            operator:
              v.get('gte') === '0' ? 'greaterThan' : 'greaterThanOrEqual',
            value: threshold(v),
            iconType,
            iconId: String(reverse ? i : values.length - 1 - i)
          }))
          .reverse()
      };
    }
  }
  return null;
}

export function cfRuleXml(
  rule: CfRule,
  priority: number,
  styles: StyleWriter,
  p: string
): string {
  const { rule: r } = rule;
  const head = `priority="${priority}"${rule.stopIfTrue ? ' stopIfTrue="1"' : ''}`;
  const formula = (text: unknown) =>
    `<${p}formula>${encodeText(String(text).replace(/^=/, ''))}</${p}formula>`;
  const cfvo = (v: ValueConfig) =>
    `<${p}cfvo type="${v.type}"${v.value === undefined || v.type === 'min' || v.type === 'max' ? '' : ` val="${encodeAttr(String(v.value).replace(/^=/, ''))}"`}/>`;
  const color = (text: string) => `FF${text.replace('#', '').toUpperCase()}`;
  if (r.type === 'highlightCell') {
    const open = `<${p}cfRule type="%" dxfId="${styles.differential(r.style ?? {})}" ${head}`;
    const as = (type: string, attrs = '', inner = '') =>
      `${open.replace('%', type)}${attrs}${inner ? `>${inner}</${p}cfRule>` : '/>'}`;
    const range = rule.ranges[0]!;
    const cell = cellName(range.startRow, range.startColumn);
    const text = String(r.value ?? '');
    const quoted = `"${text.replace(/"/g, '""')}"`;
    switch (r.subType) {
      case 'number':
        return as(
          'cellIs',
          ` operator="${r.operator}"`,
          ([] as unknown[]).concat(r.value ?? 0).map(formula).join('')
        );
      case 'formula':
        return as('expression', '', formula(r.value));
      case 'rank':
        return as(
          'top10',
          `${r.isPercent ? ' percent="1"' : ''}${r.isBottom ? ' bottom="1"' : ''} rank="${Number(r.value) || 10}"`
        );
      case 'average':
        return as(
          'aboveAverage',
          `${/^less/.test(r.operator ?? '') ? ' aboveAverage="0"' : ''}${/OrEqual$/.test(r.operator ?? '') ? ' equalAverage="1"' : ''}`
        );
      case 'duplicateValues':
      case 'uniqueValues':
        return as(r.subType);
      case 'timePeriod':
        return as(
          'timePeriod',
          ` timePeriod="${r.operator}"`,
          formula(timePeriodFormula(r.operator ?? 'today', cell))
        );
      case 'text': {
        const formulas: Record<string, [string, string]> = {
          containsText: ['containsText', `NOT(ISERROR(SEARCH(${quoted},${cell})))`],
          notContainsText: ['notContainsText', `ISERROR(SEARCH(${quoted},${cell}))`],
          beginsWith: ['beginsWith', `LEFT(${cell},${text.length})=${quoted}`],
          endsWith: ['endsWith', `RIGHT(${cell},${text.length})=${quoted}`],
          containsBlanks: ['containsBlanks', `LEN(TRIM(${cell}))=0`],
          notContainsBlanks: ['notContainsBlanks', `LEN(TRIM(${cell}))>0`],
          containsErrors: ['containsErrors', `ISERROR(${cell})`],
          notContainsErrors: ['notContainsErrors', `NOT(ISERROR(${cell}))`]
        };
        const found = formulas[r.operator ?? ''];
        if (!found)
          return as(
            'expression',
            '',
            formula(
              r.operator === 'notEqual'
                ? `${cell}<>${quoted}`
                : `${cell}=${quoted}`
            )
          );
        const named = !/Blanks|Errors/.test(found[0]);
        return as(
          found[0],
          named
            ? ` operator="${found[0].replace('notContainsText', 'notContains')}" text="${encodeAttr(text)}"`
            : '',
          formula(found[1])
        );
      }
    }
    return as('expression', '', formula('FALSE'));
  }
  if (r.type === 'colorScale') {
    const config = r.config as { color: string; value: ValueConfig }[];
    return `<${p}cfRule type="colorScale" ${head}><${p}colorScale>${config.map((c) => cfvo(c.value)).join('')}${config.map((c) => `<${p}color rgb="${color(c.color)}"/>`).join('')}</${p}colorScale></${p}cfRule>`;
  }
  if (r.type === 'dataBar') {
    const config = r.config as {
      min: ValueConfig;
      max: ValueConfig;
      positiveColor: string;
    };
    return `<${p}cfRule type="dataBar" ${head}><${p}dataBar${r.isShowValue === false ? ' showValue="0"' : ''}>${cfvo(config.min)}${cfvo(config.max)}<${p}color rgb="${color(config.positiveColor)}"/></${p}dataBar></${p}cfRule>`;
  }
  const config = [
    ...(r.config as {
      operator: string;
      value: ValueConfig;
      iconType: string;
      iconId: string;
    }[])
  ].reverse();
  const reverse = config.length > 1 && config[0]!.iconId === '0';
  return `<${p}cfRule type="iconSet" ${head}><${p}iconSet iconSet="${config[0]!.iconType}"${r.isShowValue === false ? ' showValue="0"' : ''}${reverse ? ' reverse="1"' : ''}>${config.map((c, i) => (i === 0 ? `<${p}cfvo type="percent" val="0"/>` : cfvo(c.value))).join('')}</${p}iconSet></${p}cfRule>`;
}

function timePeriodFormula(period: string, cell: string): string {
  const day = `FLOOR(${cell},1)`;
  switch (period) {
    case 'yesterday':
      return `${day}=TODAY()-1`;
    case 'tomorrow':
      return `${day}=TODAY()+1`;
    case 'last7Days':
      return `AND(TODAY()-${day}<=6,${day}<=TODAY())`;
    case 'thisMonth':
      return `AND(MONTH(${cell})=MONTH(TODAY()),YEAR(${cell})=YEAR(TODAY()))`;
    case 'lastMonth':
      return `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),-1)),YEAR(${cell})=YEAR(EDATE(TODAY(),-1)))`;
    case 'nextMonth':
      return `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),1)),YEAR(${cell})=YEAR(EDATE(TODAY(),1)))`;
    case 'thisWeek':
      return `AND(TODAY()-${day}<=WEEKDAY(TODAY())-1,${day}-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'lastWeek':
      return `AND(TODAY()-${day}>=WEEKDAY(TODAY()),TODAY()-${day}<WEEKDAY(TODAY())+7)`;
    case 'nextWeek':
      return `AND(${day}-TODAY()>7-WEEKDAY(TODAY()),${day}-TODAY()<=14-WEEKDAY(TODAY()))`;
    default:
      return `${day}=TODAY()`;
  }
}

const ERROR_STYLES = ['information', 'stop', 'warning'];

export function readDvRule(
  node: XmlNode,
  uid: string,
  extended = false
): DvRule | null {
  const type = node.get('type') ?? 'none';
  const sqref = extended ? node.child('sqref')?.text : node.get('sqref');
  if (!sqref) return null;
  const formula = (name: string) => {
    const child = node.child(name);
    const text = (extended ? child?.child('f') : child)?.text;
    if (text === undefined || text === '') return undefined;
    if (/^"(?:[^"]|"")*"$/.test(text))
      return text.slice(1, -1).replace(/""/g, '"');
    return numeric(text) === undefined ? `=${text}` : text;
  };
  const listed = type === 'list' || type === 'custom' || type === 'none';
  return {
    uid,
    type: type === 'none' ? 'any' : type,
    ...(listed ? {} : { operator: node.get('operator') ?? 'between' }),
    formula1: formula('formula1'),
    formula2: formula('formula2'),
    allowBlank: isOn(node.get('allowBlank')),
    showErrorMessage: isOn(node.get('showErrorMessage')),
    error: node.get('error'),
    errorTitle: node.get('errorTitle'),
    errorStyle: Math.max(
      0,
      ERROR_STYLES.indexOf(node.get('errorStyle') ?? 'stop')
    ),
    showInputMessage: isOn(node.get('showInputMessage')),
    prompt: node.get('prompt'),
    promptTitle: node.get('promptTitle'),
    // The file's flag means the opposite of its name.
    showDropDown: !isOn(node.get('showDropDown')),
    ranges: parseSqref(sqref)
  };
}

/** Validation types Excel knows; the editor's checkbox becomes a list. */
export function dvRuleXml(rule: DvRule, p: string): string {
  const checkbox = rule.type === 'checkbox';
  const type = checkbox || rule.type === 'listMultiple' ? 'list' : rule.type;
  const formula = (name: string, value: string | undefined) => {
    if (value === undefined || value === '') return '';
    const text = value.startsWith('=')
      ? value.slice(1)
      : type === 'list'
        ? `"${value.replace(/"/g, '""')}"`
        : numeric(value) === undefined
          ? `"${value.replace(/"/g, '""')}"`
          : value;
    return `<${p}${name}>${encodeText(text)}</${p}${name}>`;
  };
  const first = checkbox
    ? [rule.formula1 || 'TRUE', rule.formula2 || 'FALSE'].join(',')
    : rule.formula1;
  const attrs: [string, string | undefined][] = [
    ['type', type === 'any' ? undefined : type],
    [
      'errorStyle',
      rule.errorStyle === undefined || rule.errorStyle === 1
        ? undefined
        : ERROR_STYLES[rule.errorStyle]
    ],
    [
      'operator',
      rule.operator && rule.operator !== 'between' && type !== 'list'
        ? rule.operator
        : undefined
    ],
    ['allowBlank', rule.allowBlank === false ? undefined : '1'],
    [
      'showDropDown',
      type === 'list' && rule.showDropDown === false ? '1' : undefined
    ],
    ['showInputMessage', rule.showInputMessage ? '1' : undefined],
    ['showErrorMessage', rule.showErrorMessage ? '1' : undefined],
    ['errorTitle', rule.errorTitle],
    ['error', rule.error],
    ['promptTitle', rule.promptTitle],
    ['prompt', rule.prompt],
    ['sqref', sqrefName(rule.ranges)]
  ];
  const inner =
    type === 'any'
      ? ''
      : formula('formula1', first) +
        (checkbox ? '' : formula('formula2', rule.formula2));
  const open = `<${p}dataValidation${attrs
    .filter(([, value]) => value)
    .map(([key, value]) => ` ${key}="${encodeAttr(value!)}"`)
    .join('')}`;
  return inner ? `${open}>${inner}</${p}dataValidation>` : `${open}/>`;
}

export const rangesKey = (ranges: Range[]) =>
  ranges
    .map(
      (r) => `${r.startRow},${r.startColumn},${r.endRow},${r.endColumn}`
    )
    .sort()
    .join(' ');
