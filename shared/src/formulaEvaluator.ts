import type { ASTNode } from './formulaParser';
import { parseRangeAddress, expandRange, positionToCellRef } from './cellRef';
import type { CellKey, SheetLike } from './types';

export interface VolatileContext {
  now: Date;
  today: string;
}

export class FormulaEvalError extends Error {
  public code: string;
  constructor(code: string, message?: string) {
    super(message ?? code);
    this.code = code;
    this.name = 'FormulaEvalError';
  }
}

export interface EvalCellState {
  raw: string;
  formula: string | null;
  error?: string;
  visiting?: boolean;
}

export type CellStateReader = (key: CellKey) => EvalCellState;

export class FormulaEvaluator {
  private reader: CellStateReader;
  private sheetResolver: (nameOrId: string) => SheetLike | undefined;
  private currentSheetId: string;
  private volatileContext: VolatileContext;

  constructor(
    reader: CellStateReader,
    sheetResolver: (nameOrId: string) => SheetLike | undefined,
    currentSheetId: string,
    volatileContext: VolatileContext
  ) {
    this.reader = reader;
    this.sheetResolver = sheetResolver;
    this.currentSheetId = currentSheetId;
    this.volatileContext = volatileContext;
  }

  evaluateCell(key: CellKey, ast: ASTNode, currentSheetId?: string): { value: string; error?: string } {
    const prevSheet = this.currentSheetId;
    if (currentSheetId) {
      this.currentSheetId = currentSheetId;
    }
    try {
      const result = this.evalNode(ast);
      return { value: this.stringify(result) };
    } catch (e) {
      const code = e instanceof FormulaEvalError ? e.code : '#VALUE!';
      return { value: '', error: code };
    } finally {
      this.currentSheetId = prevSheet;
    }
  }

  private evalNode(node: ASTNode): number | string | boolean {
    switch (node.type) {
      case 'Number':
        return node.value;
      case 'String':
        return node.value;
      case 'Boolean':
        return node.value;
      case 'CellRef':
        return this.evalCellRef(node.ref, node.sheetName);
      case 'Range':
        return this.evalRange(node.range, node.sheetName);
      case 'UnaryOp': {
        const val = this.evalNode(node.operand);
        if (typeof val !== 'number') throw new FormulaEvalError('#VALUE!');
        return node.op === '-' ? -val : val;
      }
      case 'BinaryOp':
        return this.evalBinaryOp(node);
      case 'Function':
        return this.evalFunction(node);
    }
  }

  private resolveSheetId(sheetName?: string): string {
    if (!sheetName) return this.currentSheetId;
    const sheet = this.sheetResolver(sheetName);
    if (!sheet) throw new FormulaEvalError('#REF!');
    return sheet.id;
  }

  private makeKey(sheetId: string, address: string): CellKey {
    return `${sheetId}!${address.toUpperCase()}`;
  }

  private readCellValue(key: CellKey): number | string {
    const state = this.reader(key);
    if (state.visiting) {
      throw new FormulaEvalError('#CIRCULAR!');
    }
    if (state.error) {
      throw new FormulaEvalError(state.error);
    }
    return this.coerceNumberOrString(state.raw);
  }

  private evalCellRef(ref: string, sheetName: string | undefined): number | string {
    const sheetId = this.resolveSheetId(sheetName);
    const key = this.makeKey(sheetId, ref);
    return this.readCellValue(key);
  }

  private evalRange(range: string, sheetName?: string): number {
    const values = this.getRangeValues(range, sheetName);
    return values.length > 0 ? values[0] : 0;
  }

  private getRangeValues(range: string, sheetName?: string): number[] {
    const sheetId = this.resolveSheetId(sheetName);
    const cells = expandRange(range);
    const values: number[] = [];
    for (const addr of cells) {
      const key = this.makeKey(sheetId, addr);
      const state = this.reader(key);
      if (state.visiting) {
        throw new FormulaEvalError('#CIRCULAR!');
      }
      if (state.error) {
        throw new FormulaEvalError(state.error);
      }
      const num = parseFloat(state.raw);
      if (!isNaN(num) && state.raw !== '') {
        values.push(num);
      }
    }
    return values;
  }

  private getRangeValuesWithText(range: string, sheetName?: string): { raw: string; num: number }[] {
    const sheetId = this.resolveSheetId(sheetName);
    const cells = expandRange(range);
    const result: { raw: string; num: number }[] = [];
    for (const addr of cells) {
      const key = this.makeKey(sheetId, addr);
      const state = this.reader(key);
      if (state.error) throw new FormulaEvalError(state.error);
      const num = parseFloat(state.raw);
      result.push({ raw: state.raw, num: isNaN(num) ? 0 : num });
    }
    return result;
  }

  private evalBinaryOp(node: Extract<ASTNode, { type: 'BinaryOp' }>): number | boolean {
    const left = this.evalNode(node.left);
    const right = this.evalNode(node.right);
    if (['>', '<', '>=', '<=', '=', '!='].includes(node.op)) {
      return this.compare(left, right, node.op);
    }
    const ln = this.toNumber(left);
    const rn = this.toNumber(right);
    switch (node.op) {
      case '+':
        return ln + rn;
      case '-':
        return ln - rn;
      case '*':
        return ln * rn;
      case '/':
        if (rn === 0) throw new FormulaEvalError('#DIV/0!');
        return ln / rn;
      default:
        throw new FormulaEvalError('#VALUE!');
    }
  }

  private compare(left: number | string | boolean, right: number | string | boolean, op: string): boolean {
    const ln = typeof left === 'number' ? left : parseFloat(String(left));
    const rn = typeof right === 'number' ? right : parseFloat(String(right));
    const bothNumeric =
      typeof left === 'number' && typeof right === 'number'
        ? true
        : !isNaN(ln) && !isNaN(rn) && String(left).trim() !== '' && String(right).trim() !== '';
    if (bothNumeric) {
      switch (op) {
        case '>': return ln > rn;
        case '<': return ln < rn;
        case '>=': return ln >= rn;
        case '<=': return ln <= rn;
        case '=': return ln === rn;
        case '!=': return ln !== rn;
      }
    }
    const ls = String(left);
    const rs = String(right);
    switch (op) {
      case '>': return ls > rs;
      case '<': return ls < rs;
      case '>=': return ls >= rs;
      case '<=': return ls <= rs;
      case '=': return ls === rs;
      case '!=': return ls !== rs;
    }
    return false;
  }

  private evalFunction(node: Extract<ASTNode, { type: 'Function' }>): number | string {
    switch (node.name) {
      case 'SUM':
        return this.evalSum(node.args);
      case 'AVERAGE':
        return this.evalAverage(node.args);
      case 'MAX':
        return this.evalMax(node.args);
      case 'MIN':
        return this.evalMin(node.args);
      case 'COUNT':
        return this.evalCount(node.args);
      case 'IF':
        return this.evalIf(node.args);
      case 'VLOOKUP':
        return this.evalVLookup(node.args);
      case 'CONCATENATE':
        return this.evalConcatenate(node.args);
      case 'LEFT':
        return this.evalLeft(node.args);
      case 'RIGHT':
        return this.evalRight(node.args);
      case 'MID':
        return this.evalMid(node.args);
      case 'TODAY':
        if (node.args.length !== 0) throw new FormulaEvalError('#VALUE!');
        return this.volatileContext.today;
      case 'NOW':
        if (node.args.length !== 0) throw new FormulaEvalError('#VALUE!');
        return this.volatileContext.now.toISOString();
      case 'ROUND':
        return this.evalRound(node.args);
      case 'SUMIF':
        return this.evalSumIf(node.args);
      case 'COUNTIF':
        return this.evalCountIf(node.args);
      default:
        throw new FormulaEvalError('#NAME?');
    }
  }

  private flattenArgs(args: ASTNode[]): number[] {
    const values: number[] = [];
    for (const arg of args) {
      if (arg.type === 'Range') {
        values.push(...this.getRangeValues(arg.range, arg.sheetName));
      } else {
        const v = this.evalNode(arg);
        values.push(this.toNumber(v));
      }
    }
    return values;
  }

  private evalSum(args: ASTNode[]): number {
    return this.flattenArgs(args).reduce((s, v) => s + v, 0);
  }

  private evalAverage(args: ASTNode[]): number {
    const values = this.flattenArgs(args);
    if (values.length === 0) return 0;
    return values.reduce((s, v) => s + v, 0) / values.length;
  }

  private evalMax(args: ASTNode[]): number {
    const values = this.flattenArgs(args);
    return values.length === 0 ? 0 : Math.max(...values);
  }

  private evalMin(args: ASTNode[]): number {
    const values = this.flattenArgs(args);
    return values.length === 0 ? 0 : Math.min(...values);
  }

  private evalCount(args: ASTNode[]): number {
    return this.flattenArgs(args).length;
  }

  private evalIf(args: ASTNode[]): number | string {
    if (args.length !== 3) throw new FormulaEvalError('#VALUE!');
    const condition = this.evalNode(args[0]);
    const bool = this.toBoolean(condition);
    const result = this.evalNode(args[bool ? 1 : 2]);
    return typeof result === 'boolean' ? (result ? 1 : 0) : result;
  }

  private evalVLookup(args: ASTNode[]): number | string {
    if (args.length < 3 || args.length > 4) throw new FormulaEvalError('#VALUE!');
    const lookupValue = this.evalNode(args[0]);
    if (args[1].type !== 'Range') throw new FormulaEvalError('#VALUE!');
    const colIndex = this.toNumber(this.evalNode(args[2]));
    if (colIndex < 1) throw new FormulaEvalError('#VALUE!');
    const rangeLookup = args.length === 4 ? this.toBoolean(this.evalNode(args[3])) : true;
    const exactMatch = !rangeLookup;

    const range = args[1];
    const sheetId = this.resolveSheetId(range.sheetName);
    const parsed = parseRangeAddress(range.range);
    const colCount = parsed.endCol - parsed.startCol + 1;
    if (colIndex > colCount) throw new FormulaEvalError('#REF!');
    const resultCol = parsed.startCol + colIndex - 1;
    const lookupStr = String(lookupValue);

    let bestRow = -1;
    let bestNum = -Infinity;
    for (let row = parsed.startRow; row <= parsed.endRow; row++) {
      const lookupAddr = positionToCellRef(row, parsed.startCol);
      const lookupCell = this.reader(this.makeKey(sheetId, lookupAddr));
      if (lookupCell.error) throw new FormulaEvalError(lookupCell.error);
      if (exactMatch) {
        if (lookupCell.raw === lookupStr) {
          return this.readVLookupResult(sheetId, row, resultCol);
        }
      } else {
        const cellNum = parseFloat(lookupCell.raw);
        const lookupNum = parseFloat(lookupStr);
        if (!isNaN(cellNum) && !isNaN(lookupNum) && cellNum <= lookupNum) {
          if (cellNum > bestNum) {
            bestNum = cellNum;
            bestRow = row;
          }
        }
      }
    }
    if (!exactMatch && bestRow >= 0) {
      return this.readVLookupResult(sheetId, bestRow, resultCol);
    }
    return '#N/A';
  }

  private readVLookupResult(sheetId: string, row: number, col: number): number | string {
    const addr = positionToCellRef(row, col);
    const cell = this.reader(this.makeKey(sheetId, addr));
    if (cell.error) throw new FormulaEvalError(cell.error);
    return this.coerceNumberOrString(cell.raw);
  }

  private evalConcatenate(args: ASTNode[]): string {
    if (args.length === 0) throw new FormulaEvalError('#VALUE!');
    let result = '';
    for (const arg of args) {
      result += String(this.evalNode(arg));
    }
    return result;
  }

  private evalLeft(args: ASTNode[]): string {
    if (args.length !== 2) throw new FormulaEvalError('#VALUE!');
    const text = String(this.evalNode(args[0]));
    const length = Math.floor(this.toNumber(this.evalNode(args[1])));
    if (length < 0) throw new FormulaEvalError('#VALUE!');
    return text.substring(0, length);
  }

  private evalRight(args: ASTNode[]): string {
    if (args.length !== 2) throw new FormulaEvalError('#VALUE!');
    const text = String(this.evalNode(args[0]));
    const length = Math.floor(this.toNumber(this.evalNode(args[1])));
    if (length < 0) throw new FormulaEvalError('#VALUE!');
    return text.substring(Math.max(0, text.length - length));
  }

  private evalMid(args: ASTNode[]): string {
    if (args.length !== 3) throw new FormulaEvalError('#VALUE!');
    const text = String(this.evalNode(args[0]));
    const start = Math.floor(this.toNumber(this.evalNode(args[1])));
    const length = Math.floor(this.toNumber(this.evalNode(args[2])));
    if (start < 1 || length < 0) throw new FormulaEvalError('#VALUE!');
    return text.substring(start - 1, start - 1 + length);
  }

  private evalRound(args: ASTNode[]): number {
    if (args.length !== 2) throw new FormulaEvalError('#VALUE!');
    const num = this.toNumber(this.evalNode(args[0]));
    const decimals = this.toNumber(this.evalNode(args[1]));
    const factor = Math.pow(10, Math.floor(decimals));
    return Math.round(num * factor) / factor;
  }

  private matchCondition(cellValue: string, condition: string): boolean {
    const match = condition.match(/^(>=|<=|>|<|=|!=)?(.*)$/);
    if (!match) return false;
    const operator = match[1] || '=';
    const criteria = match[2];
    const numValue = parseFloat(cellValue);
    const numCriteria = parseFloat(criteria);
    const hasWildcard = criteria.includes('*') || criteria.includes('?');
    if (hasWildcard) {
      const pattern = criteria.replace(/\./g, '\\.').replace(/\*/g, '.*').replace(/\?/g, '.');
      return new RegExp(`^${pattern}$`, 'i').test(cellValue);
    }
    if (!isNaN(numValue) && !isNaN(numCriteria)) {
      switch (operator) {
        case '>': return numValue > numCriteria;
        case '<': return numValue < numCriteria;
        case '>=': return numValue >= numCriteria;
        case '<=': return numValue <= numCriteria;
        case '=': return numValue === numCriteria;
        case '!=': return numValue !== numCriteria;
      }
    }
    return cellValue.toLowerCase() === criteria.toLowerCase();
  }

  private evalSumIf(args: ASTNode[]): number {
    if (args.length < 2 || args.length > 3) throw new FormulaEvalError('#VALUE!');
    if (args[0].type !== 'Range') throw new FormulaEvalError('#VALUE!');
    const rangeInfo = args[0];
    const condition = String(this.evalNode(args[1]));
    let sumRange = rangeInfo;
    if (args.length === 3) {
      if (args[2].type !== 'Range') throw new FormulaEvalError('#VALUE!');
      sumRange = args[2];
    }
    const rangeValues = this.getRangeValuesWithText(rangeInfo.range, rangeInfo.sheetName);
    const sumValues = this.getRangeValuesWithText(sumRange.range, sumRange.sheetName);
    let sum = 0;
    for (let i = 0; i < Math.min(rangeValues.length, sumValues.length); i++) {
      if (this.matchCondition(rangeValues[i].raw, condition)) {
        sum += sumValues[i].num;
      }
    }
    return sum;
  }

  private evalCountIf(args: ASTNode[]): number {
    if (args.length !== 2) throw new FormulaEvalError('#VALUE!');
    if (args[0].type !== 'Range') throw new FormulaEvalError('#VALUE!');
    const condition = String(this.evalNode(args[1]));
    const values = this.getRangeValuesWithText(args[0].range, args[0].sheetName);
    let count = 0;
    for (const v of values) {
      if (this.matchCondition(v.raw, condition)) count++;
    }
    return count;
  }

  private toNumber(v: number | string | boolean): number {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const num = parseFloat(v);
    if (isNaN(num)) throw new FormulaEvalError('#VALUE!');
    return num;
  }

  private toBoolean(v: number | string | boolean): boolean {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    return v.toLowerCase() === 'true';
  }

  private coerceNumberOrString(raw: string): number | string {
    if (raw === '') return '';
    const num = parseFloat(raw);
    if (!isNaN(num) && /^-?\d+(\.\d+)?$/.test(raw.trim())) return num;
    return raw;
  }

  private stringify(v: number | string | boolean): string {
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
}
