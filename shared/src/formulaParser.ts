import {
  VALUE_ERROR,
  REF_ERROR,
  NAME_ERROR,
  DIV0_ERROR,
  NA_ERROR,
  type FormulaReference,
  type SheetNameResolver,
  type EvaluationHost,
} from './types';
import { cellRefToPosition, getRangeAddresses, parseRangeRef, positionToCellRef } from './cellRef';

type TokenType =
  | 'NUMBER'
  | 'STRING'
  | 'IDENTIFIER'
  | 'OPERATOR'
  | 'LPAREN'
  | 'RPAREN'
  | 'COMMA'
  | 'EXCLAMATION'
  | 'COLON'
  | 'EOF';

interface Token {
  type: TokenType;
  value: string;
}

class Tokenizer {
  private input: string;
  private pos = 0;
  constructor(input: string) {
    this.input = input;
  }

  private peek(): string | null {
    return this.pos < this.input.length ? this.input[this.pos] : null;
  }
  private advance(): string | null {
    return this.pos < this.input.length ? this.input[this.pos++] : null;
  }
  private skipWhitespace(): void {
    while (this.peek() && /\s/.test(this.peek()!)) this.advance();
  }

  private readNumber(): string {
    let result = '';
    while (this.peek() && /[0-9.]/.test(this.peek()!)) result += this.advance();
    return result;
  }

  private readString(): string {
    this.advance();
    let result = '';
    while (this.peek() && this.peek() !== '"') result += this.advance();
    this.advance();
    return result;
  }

  private readIdentifier(): string {
    let result = '';
    while (this.peek() && /[A-Za-z0-9_]/.test(this.peek()!)) result += this.advance();
    return result;
  }

  tokenize(): Token[] {
    const tokens: Token[] = [];
    while (this.pos < this.input.length) {
      this.skipWhitespace();
      const ch = this.peek();
      if (ch === null) break;
      if (ch === '"') { tokens.push({ type: 'STRING', value: this.readString() }); continue; }
      if (/[0-9]/.test(ch)) { tokens.push({ type: 'NUMBER', value: this.readNumber() }); continue; }
      if (/[A-Za-z_']/.test(ch)) {
        if (ch === "'") {
          let quoted = "'";
          this.advance();
          while (this.peek() && this.peek() !== "'") quoted += this.advance();
          quoted += this.advance();
          tokens.push({ type: 'IDENTIFIER', value: quoted });
          continue;
        }
        tokens.push({ type: 'IDENTIFIER', value: this.readIdentifier() });
        continue;
      }
      if (ch === '(') { tokens.push({ type: 'LPAREN', value: this.advance()! }); continue; }
      if (ch === ')') { tokens.push({ type: 'RPAREN', value: this.advance()! }); continue; }
      if (ch === ',') { tokens.push({ type: 'COMMA', value: this.advance()! }); continue; }
      if (ch === '!') { tokens.push({ type: 'EXCLAMATION', value: this.advance()! }); continue; }
      if (ch === ':') { tokens.push({ type: 'COLON', value: this.advance()! }); continue; }
      if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
        tokens.push({ type: 'OPERATOR', value: this.advance()! });
        continue;
      }
      if (ch === '>' || ch === '<' || ch === '=' || ch === '!') {
        let op = this.advance()!;
        if (this.peek() === '=') op += this.advance()!;
        tokens.push({ type: 'OPERATOR', value: op });
        continue;
      }
      if (ch === '&') { tokens.push({ type: 'OPERATOR', value: this.advance()! }); continue; }
      throw new FormulaParseError(VALUE_ERROR);
    }
    tokens.push({ type: 'EOF', value: '' });
    return tokens;
  }
}

export class FormulaParseError extends Error {
  errorValue: string;
  constructor(errorValue: string) {
    super(errorValue);
    this.errorValue = errorValue;
    this.name = 'FormulaParseError';
  }
}

export type ASTNode =
  | { type: 'Number'; value: number }
  | { type: 'String'; value: string }
  | { type: 'Boolean'; value: boolean }
  | { type: 'CellRef'; ref: string; sheetName?: string; sheetId?: string }
  | { type: 'Range'; startRef: string; endRef: string; sheetName?: string; sheetId?: string }
  | { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'UnaryOp'; op: string; operand: ASTNode }
  | { type: 'Function'; name: string; args: ASTNode[] };

class Parser {
  private tokens: Token[];
  private pos = 0;
  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token { return this.tokens[this.pos]; }
  private consume(type: TokenType, expected?: string): Token {
    const token = this.tokens[this.pos++];
    if (!token || token.type !== type || (expected && token.value !== expected)) {
      throw new FormulaParseError(VALUE_ERROR);
    }
    return token;
  }

  parse(): ASTNode {
    const node = this.parseExpression();
    if (this.peek().type !== 'EOF') throw new FormulaParseError(VALUE_ERROR);
    return node;
  }

  private parseExpression(): ASTNode { return this.parseComparison(); }

  private parseComparison(): ASTNode {
    let left = this.parseConcat();
    while (
      this.peek().type === 'OPERATOR' &&
      ['>', '<', '>=', '<=', '=', '!='].includes(this.peek().value)
    ) {
      const op = this.consume('OPERATOR').value;
      const right = this.parseConcat();
      left = { type: 'BinaryOp', op, left, right };
    }
    return left;
  }

  private parseConcat(): ASTNode {
    let left = this.parseAddSub();
    while (this.peek().type === 'OPERATOR' && this.peek().value === '&') {
      this.consume('OPERATOR');
      const right = this.parseAddSub();
      left = { type: 'BinaryOp', op: '&', left, right };
    }
    return left;
  }

  private parseAddSub(): ASTNode {
    let left = this.parseMulDiv();
    while (this.peek().type === 'OPERATOR' && ['+', '-'].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      const right = this.parseMulDiv();
      left = { type: 'BinaryOp', op, left, right };
    }
    return left;
  }

  private parseMulDiv(): ASTNode {
    let left = this.parseUnary();
    while (this.peek().type === 'OPERATOR' && ['*', '/'].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      const right = this.parseUnary();
      left = { type: 'BinaryOp', op, left, right };
    }
    return left;
  }

  private parseUnary(): ASTNode {
    if (this.peek().type === 'OPERATOR' && (this.peek().value === '-' || this.peek().value === '+')) {
      const op = this.consume('OPERATOR').value;
      const operand = this.parseUnary();
      return op === '-' ? { type: 'UnaryOp', op: '-', operand } : operand;
    }
    return this.parsePrimary();
  }

  private parsePrimary(): ASTNode {
    const token = this.peek();
    if (token.type === 'NUMBER') {
      this.consume('NUMBER');
      return { type: 'Number', value: parseFloat(token.value) };
    }
    if (token.type === 'STRING') {
      this.consume('STRING');
      return { type: 'String', value: token.value };
    }
    if (token.type === 'LPAREN') {
      this.consume('LPAREN');
      const node = this.parseExpression();
      this.consume('RPAREN');
      return node;
    }
    if (token.type === 'IDENTIFIER') {
      const identifier = token.value;
      const upper = identifier.toUpperCase().replace(/^'|'$/g, '');
      if (upper === 'TRUE') { this.consume('IDENTIFIER'); return { type: 'Boolean', value: true }; }
      if (upper === 'FALSE') { this.consume('IDENTIFIER'); return { type: 'Boolean', value: false }; }
      if (this.tokens[this.pos + 1]?.type === 'LPAREN') {
        this.consume('IDENTIFIER');
        this.consume('LPAREN');
        const args: ASTNode[] = [];
        if (this.peek().type !== 'RPAREN') {
          args.push(this.parseExpression());
          while (this.peek().type === 'COMMA') {
            this.consume('COMMA');
            args.push(this.parseExpression());
          }
        }
        this.consume('RPAREN');
        return { type: 'Function', name: upper, args };
      }
      return this.parseCellOrRange();
    }
    throw new FormulaParseError(VALUE_ERROR);
  }

  private parseCellOrRange(): ASTNode {
    const firstToken = this.peek();
    let sheetName: string | undefined;
    if (this.tokens[this.pos + 1]?.type === 'EXCLAMATION') {
      let raw = firstToken.value;
      if (raw.startsWith("'") && raw.endsWith("'")) raw = raw.substring(1, raw.length - 1);
      sheetName = raw;
      this.consume('IDENTIFIER');
      this.consume('EXCLAMATION');
    }

    const cellToken = this.peek();
    if (cellToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(cellToken.value)) {
      throw new FormulaParseError(REF_ERROR);
    }
    const cellRef = cellToken.value.toUpperCase();
    this.consume('IDENTIFIER');

    if (this.peek().type === 'COLON') {
      this.consume('COLON');
      const endToken = this.peek();
      if (endToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(endToken.value)) {
        throw new FormulaParseError(REF_ERROR);
      }
      const endRef = endToken.value.toUpperCase();
      this.consume('IDENTIFIER');
      return { type: 'Range', startRef: cellRef, endRef, sheetName };
    }
    return { type: 'CellRef', ref: cellRef, sheetName };
  }
}

export function parseFormula(formula: string): ASTNode {
  if (!formula.startsWith('=')) throw new FormulaParseError(VALUE_ERROR);
  const expression = formula.substring(1).trim();
  if (!expression) throw new FormulaParseError(VALUE_ERROR);
  const tokens = new Tokenizer(expression).tokenize();
  return new Parser(tokens).parse();
}

export function resolveAST(
  ast: ASTNode,
  currentSheetId: string,
  resolveSheet: SheetNameResolver
): ASTNode {
  const walk = (node: ASTNode): ASTNode => {
    switch (node.type) {
      case 'Number':
      case 'String':
      case 'Boolean':
        return node;
      case 'UnaryOp':
        return { ...node, operand: walk(node.operand) };
      case 'BinaryOp':
        return { ...node, left: walk(node.left), right: walk(node.right) };
      case 'Function':
        return { ...node, args: node.args.map(walk) };
      case 'CellRef': {
        const sheetId = node.sheetName ? resolveSheet(node.sheetName) : currentSheetId;
        if (!sheetId) throw new FormulaParseError(REF_ERROR);
        return { ...node, sheetId };
      }
      case 'Range': {
        const sheetId = node.sheetName ? resolveSheet(node.sheetName) : currentSheetId;
        if (!sheetId) throw new FormulaParseError(REF_ERROR);
        return { ...node, sheetId };
      }
    }
  };
  return walk(ast);
}

export function extractReferences(ast: ASTNode): FormulaReference[] {
  const refs: FormulaReference[] = [];
  const walk = (node: ASTNode) => {
    switch (node.type) {
      case 'Number':
      case 'String':
      case 'Boolean':
        return;
      case 'UnaryOp':
        walk(node.operand);
        return;
      case 'BinaryOp':
        walk(node.left);
        walk(node.right);
        return;
      case 'Function':
        node.args.forEach(walk);
        return;
      case 'CellRef': {
        if (!node.sheetId) throw new FormulaParseError(REF_ERROR);
        refs.push({
          sheetId: node.sheetId,
          startAddress: node.ref,
          endAddress: node.ref,
        });
        return;
      }
      case 'Range': {
        if (!node.sheetId) throw new FormulaParseError(REF_ERROR);
        refs.push({
          sheetId: node.sheetId,
          startAddress: node.startRef,
          endAddress: node.endRef,
        });
        return;
      }
    }
  };
  walk(ast);
  return refs;
}

export function expandReference(ref: FormulaReference): { sheetId: string; address: string }[] {
  const parsed = parseRangeRef(`${ref.startAddress}:${ref.endAddress}`);
  return getRangeAddresses(parsed.startRow, parsed.startCol, parsed.endRow, parsed.endCol).map(
    (address) => ({ sheetId: ref.sheetId, address })
  );
}

export function isVolatileFormula(ast: ASTNode): boolean {
  let volatile = false;
  const walk = (node: ASTNode) => {
    if (volatile) return;
    if (node.type === 'Function') {
      if (node.name === 'NOW' || node.name === 'TODAY' || node.name === 'RAND') {
        volatile = true;
        return;
      }
      node.args.forEach(walk);
    } else if (node.type === 'BinaryOp') {
      walk(node.left);
      walk(node.right);
    } else if (node.type === 'UnaryOp') {
      walk(node.operand);
    }
  };
  walk(ast);
  return volatile;
}

export class FormulaEvaluator {
  private host: EvaluationHost;
  constructor(host: EvaluationHost) {
    this.host = host;
  }

  evaluate(ast: ASTNode, currentSheetId: string): number | string | boolean {
    return this.evalNode(ast, currentSheetId);
  }

  private evalNode(node: ASTNode, currentSheetId: string): number | string | boolean {
    switch (node.type) {
      case 'Number':
        return node.value;
      case 'String':
        return node.value;
      case 'Boolean':
        return node.value;
      case 'CellRef': {
        const sheetId = node.sheetId ?? (node.sheetName ? this.resolveSheet(node.sheetName) : currentSheetId);
        return this.readCell(sheetId, node.ref);
      }
      case 'Range': {
        return this.evalRange(node, currentSheetId);
      }
      case 'UnaryOp': {
        const val = this.evalNode(node.operand, currentSheetId);
        if (typeof val !== 'number') throw new FormulaParseError(VALUE_ERROR);
        return node.op === '-' ? -val : val;
      }
      case 'BinaryOp':
        return this.evalBinary(node, currentSheetId);
      case 'Function':
        return this.evalFunction(node, currentSheetId);
    }
  }

  private resolveSheet(name: string): string {
    const id = this.host.resolveSheetName(name);
    if (!id) throw new FormulaParseError(REF_ERROR);
    return id;
  }

  private readCell(sheetId: string, address: string): number | string {
    const state = this.host.getCellState(sheetId, address);
    if (!state) return 0;
    if (state.error) return state.error;
    if (state.computed === '' || state.computed == null) {
      if (state.formula) return 0;
      return state.value;
    }
    const num = parseFloat(state.computed);
    return isNaN(num) ? state.computed : num;
  }

  private readCellRaw(sheetId: string, address: string): string {
    const state = this.host.getCellState(sheetId, address);
    if (!state) return '';
    if (state.error) return state.error;
    return state.computed ?? state.value;
  }

  private getRangeNumericValues(
    node: Extract<ASTNode, { type: 'Range' }>,
    currentSheetId: string
  ): number[] {
    const sheetId = node.sheetId ?? (node.sheetName ? this.resolveSheet(node.sheetName) : currentSheetId);
    const start = cellRefToPosition(node.startRef);
    const end = cellRefToPosition(node.endRef);
    const values: number[] = [];
    for (let row = Math.min(start.row, end.row); row <= Math.max(start.row, end.row); row++) {
      for (let col = Math.min(start.col, end.col); col <= Math.max(start.col, end.col); col++) {
        const addr = positionToCellRef(row, col);
        const state = this.host.getCellState(sheetId, addr);
        if (!state || state.error) continue;
        const raw = state.computed ?? state.value;
        if (raw === '' || raw == null) continue;
        const num = parseFloat(raw);
        if (!isNaN(num)) values.push(num);
      }
    }
    return values;
  }

  private forEachRangeCell(
    node: Extract<ASTNode, { type: 'Range' }>,
    currentSheetId: string,
    fn: (sheetId: string, address: string) => void
  ): void {
    const sheetId = node.sheetId ?? (node.sheetName ? this.resolveSheet(node.sheetName) : currentSheetId);
    const start = cellRefToPosition(node.startRef);
    const end = cellRefToPosition(node.endRef);
    for (let row = Math.min(start.row, end.row); row <= Math.max(start.row, end.row); row++) {
      for (let col = Math.min(start.col, end.col); col <= Math.max(start.col, end.col); col++) {
        fn(sheetId, positionToCellRef(row, col));
      }
    }
  }

  private evalRange(node: Extract<ASTNode, { type: 'Range' }>, currentSheetId: string): number {
    const values = this.getRangeNumericValues(node, currentSheetId);
    return values.length > 0 ? values[0] : 0;
  }

  private evalBinary(
    node: Extract<ASTNode, { type: 'BinaryOp' }>,
    currentSheetId: string
  ): number | string | boolean {
    if (node.op === '&') {
      return String(this.evalNode(node.left, currentSheetId)) + String(this.evalNode(node.right, currentSheetId));
    }
    const left = this.evalNode(node.left, currentSheetId);
    const right = this.evalNode(node.right, currentSheetId);
    if (['>', '<', '>=', '<=', '=', '!='].includes(node.op)) {
      return compareValues(left, right, node.op);
    }
    const ln = toNumber(left);
    const rn = toNumber(right);
    switch (node.op) {
      case '+': return ln + rn;
      case '-': return ln - rn;
      case '*': return ln * rn;
      case '/':
        if (rn === 0) throw new FormulaParseError(DIV0_ERROR);
        return ln / rn;
      default:
        throw new FormulaParseError(VALUE_ERROR);
    }
  }

  private evalFunction(
    node: Extract<ASTNode, { type: 'Function' }>,
    currentSheetId: string
  ): number | string {
    switch (node.name) {
      case 'SUM': return this.fnSum(node.args, currentSheetId);
      case 'AVERAGE': return this.fnAverage(node.args, currentSheetId);
      case 'MAX': return this.fnMax(node.args, currentSheetId);
      case 'MIN': return this.fnMin(node.args, currentSheetId);
      case 'COUNT': return this.fnCount(node.args, currentSheetId);
      case 'IF': return this.fnIf(node.args, currentSheetId);
      case 'VLOOKUP': return this.fnVLookup(node.args, currentSheetId);
      case 'CONCATENATE': return this.fnConcatenate(node.args, currentSheetId);
      case 'LEFT': return this.fnLeft(node.args, currentSheetId);
      case 'RIGHT': return this.fnRight(node.args, currentSheetId);
      case 'MID': return this.fnMid(node.args, currentSheetId);
      case 'TODAY': return this.fnToday(node.args);
      case 'NOW': return this.fnNow(node.args);
      case 'ROUND': return this.fnRound(node.args, currentSheetId);
      case 'SUMIF': return this.fnSumIf(node.args, currentSheetId);
      case 'COUNTIF': return this.fnCountIf(node.args, currentSheetId);
      default:
        throw new FormulaParseError(NAME_ERROR);
    }
  }

  private fnSum(args: ASTNode[], sheetId: string): number {
    if (args.length !== 1) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type === 'Range') return sum(this.getRangeNumericValues(args[0], sheetId));
    return toNumber(this.evalNode(args[0], sheetId));
  }

  private fnAverage(args: ASTNode[], sheetId: string): number {
    if (args.length !== 1) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type === 'Range') {
      const v = this.getRangeNumericValues(args[0], sheetId);
      return v.length ? sum(v) / v.length : 0;
    }
    return toNumber(this.evalNode(args[0], sheetId));
  }

  private fnMax(args: ASTNode[], sheetId: string): number {
    if (args.length !== 1) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type === 'Range') {
      const v = this.getRangeNumericValues(args[0], sheetId);
      return v.length ? Math.max(...v) : 0;
    }
    return toNumber(this.evalNode(args[0], sheetId));
  }

  private fnMin(args: ASTNode[], sheetId: string): number {
    if (args.length !== 1) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type === 'Range') {
      const v = this.getRangeNumericValues(args[0], sheetId);
      return v.length ? Math.min(...v) : 0;
    }
    return toNumber(this.evalNode(args[0], sheetId));
  }

  private fnCount(args: ASTNode[], sheetId: string): number {
    if (args.length !== 1) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type === 'Range') return this.getRangeNumericValues(args[0], sheetId).length;
    const v = parseFloat(String(this.evalNode(args[0], sheetId)));
    return isNaN(v) ? 0 : 1;
  }

  private fnIf(args: ASTNode[], sheetId: string): number | string {
    if (args.length !== 3) throw new FormulaParseError(VALUE_ERROR);
    const cond = toBoolean(this.evalNode(args[0], sheetId));
    const result = cond ? this.evalNode(args[1], sheetId) : this.evalNode(args[2], sheetId);
    return typeof result === 'boolean' ? (result ? 1 : 0) : result;
  }

  private fnVLookup(args: ASTNode[], sheetId: string): number | string {
    if (args.length < 3 || args.length > 4) throw new FormulaParseError(VALUE_ERROR);
    const lookupValue = String(this.evalNode(args[0], sheetId));
    if (args[1].type !== 'Range') throw new FormulaParseError(VALUE_ERROR);
    const range = args[1];
    const colIndex = toNumber(this.evalNode(args[2], sheetId));
    const rangeLookup = args.length === 4 ? toBoolean(this.evalNode(args[3], sheetId)) : true;
    const exact = !rangeLookup;
    if (colIndex < 1) throw new FormulaParseError(VALUE_ERROR);
    const rs = cellRefToPosition(range.startRef);
    const re = cellRefToPosition(range.endRef);
    const rangeColCount = Math.abs(re.col - rs.col) + 1;
    if (colIndex > rangeColCount) throw new FormulaParseError(REF_ERROR);
    const targetSheetId = range.sheetId ?? (range.sheetName ? this.resolveSheet(range.sheetName) : sheetId);
    const lookupCol = Math.min(rs.col, re.col);
    const resultCol = lookupCol + colIndex - 1;
    const startRow = Math.min(rs.row, re.row);
    const endRow = Math.max(rs.row, re.row);
    let bestRow = -1;
    let bestNum = -Infinity;
    for (let row = startRow; row <= endRow; row++) {
      const cellVal = this.readCellRaw(targetSheetId, positionToCellRef(row, lookupCol));
      if (exact) {
        if (cellVal === lookupValue) {
          return this.readCellResult(targetSheetId, positionToCellRef(row, resultCol));
        }
      } else {
        const numCell = parseFloat(cellVal);
        const numLookup = parseFloat(lookupValue);
        if (!isNaN(numCell) && !isNaN(numLookup) && numCell <= numLookup && numCell > bestNum) {
          bestNum = numCell;
          bestRow = row;
        }
      }
    }
    if (!exact && bestRow >= 0) {
      return this.readCellResult(targetSheetId, positionToCellRef(bestRow, resultCol));
    }
    return NA_ERROR;
  }

  private readCellResult(sheetId: string, address: string): number | string {
    const state = this.host.getCellState(sheetId, address);
    if (!state) return '';
    if (state.error) return state.error;
    const raw = state.computed ?? state.value;
    const num = parseFloat(raw);
    return isNaN(num) ? raw : num;
  }

  private fnConcatenate(args: ASTNode[], sheetId: string): string {
    if (args.length === 0) throw new FormulaParseError(VALUE_ERROR);
    return args.map((a) => String(this.evalNode(a, sheetId))).join('');
  }

  private fnLeft(args: ASTNode[], sheetId: string): string {
    if (args.length !== 2) throw new FormulaParseError(VALUE_ERROR);
    const text = String(this.evalNode(args[0], sheetId));
    const length = toNumber(this.evalNode(args[1], sheetId));
    if (length < 0) throw new FormulaParseError(VALUE_ERROR);
    return text.substring(0, Math.floor(length));
  }

  private fnRight(args: ASTNode[], sheetId: string): string {
    if (args.length !== 2) throw new FormulaParseError(VALUE_ERROR);
    const text = String(this.evalNode(args[0], sheetId));
    const length = toNumber(this.evalNode(args[1], sheetId));
    if (length < 0) throw new FormulaParseError(VALUE_ERROR);
    return text.substring(Math.max(0, text.length - Math.floor(length)));
  }

  private fnMid(args: ASTNode[], sheetId: string): string {
    if (args.length !== 3) throw new FormulaParseError(VALUE_ERROR);
    const text = String(this.evalNode(args[0], sheetId));
    const start = toNumber(this.evalNode(args[1], sheetId));
    const length = toNumber(this.evalNode(args[2], sheetId));
    if (start < 1 || length < 0) throw new FormulaParseError(VALUE_ERROR);
    return text.substring(Math.floor(start) - 1, Math.floor(start) - 1 + Math.floor(length));
  }

  private fnToday(args: ASTNode[]): string {
    if (args.length !== 0) throw new FormulaParseError(VALUE_ERROR);
    const d = new Date(this.host.volatile.now);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  private fnNow(args: ASTNode[]): number {
    if (args.length !== 0) throw new FormulaParseError(VALUE_ERROR);
    return this.host.volatile.now;
  }

  private fnRound(args: ASTNode[], sheetId: string): number {
    if (args.length !== 2) throw new FormulaParseError(VALUE_ERROR);
    const num = toNumber(this.evalNode(args[0], sheetId));
    const decimals = toNumber(this.evalNode(args[1], sheetId));
    const factor = Math.pow(10, Math.floor(decimals));
    return Math.round(num * factor) / factor;
  }

  private matchCondition(cellValue: string, condition: string): boolean {
    const m = condition.match(/^(>=|<=|>|<|=|!=)?(.*)$/);
    if (!m) return false;
    const op = m[1] || '=';
    const criteria = m[2];
    const numValue = parseFloat(cellValue);
    const numCriteria = parseFloat(criteria);
    if (criteria.includes('*') || criteria.includes('?')) {
      const pattern = criteria
        .replace(/\./g, '\\.')
        .replace(/\*/g, '.*')
        .replace(/\?/g, '.');
      return new RegExp(`^${pattern}$`, 'i').test(cellValue);
    }
    if (!isNaN(numValue) && !isNaN(numCriteria)) {
      switch (op) {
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

  private fnSumIf(args: ASTNode[], sheetId: string): number {
    if (args.length < 2 || args.length > 3) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type !== 'Range') throw new FormulaParseError(VALUE_ERROR);
    const range = args[0];
    const condition = String(this.evalNode(args[1], sheetId));
    let sumRange = range;
    if (args.length === 3) {
      if (args[2].type !== 'Range') throw new FormulaParseError(VALUE_ERROR);
      sumRange = args[2];
    }
    const rangeSheetId = range.sheetId ?? (range.sheetName ? this.resolveSheet(range.sheetName) : sheetId);
    const sumSheetId = sumRange.sheetName ? this.resolveSheet(sumRange.sheetName) : sheetId;
    const rs = cellRefToPosition(range.startRef);
    const re = cellRefToPosition(range.endRef);
    const ss = cellRefToPosition(sumRange.startRef);
    let total = 0;
    let rowIdx = 0;
    for (let row = Math.min(rs.row, re.row); row <= Math.max(rs.row, re.row); row++) {
      for (let col = Math.min(rs.col, re.col); col <= Math.max(rs.col, re.col); col++) {
        const addr = positionToCellRef(row, col);
        const cellVal = this.readCellRaw(rangeSheetId, addr);
        if (this.matchCondition(cellVal, condition)) {
          const sumAddr = positionToCellRef(ss.row + rowIdx, ss.col + (col - Math.min(rs.col, re.col)));
          const sv = parseFloat(this.readCellRaw(sumSheetId, sumAddr));
          if (!isNaN(sv)) total += sv;
        }
        rowIdx++;
      }
    }
    return total;
  }

  private fnCountIf(args: ASTNode[], sheetId: string): number {
    if (args.length !== 2) throw new FormulaParseError(VALUE_ERROR);
    if (args[0].type !== 'Range') throw new FormulaParseError(VALUE_ERROR);
    const range = args[0];
    const condition = String(this.evalNode(args[1], sheetId));
    const rangeSheetId = range.sheetId ?? (range.sheetName ? this.resolveSheet(range.sheetName) : sheetId);
    let count = 0;
    this.forEachRangeCell(range, sheetId, (_sid, addr) => {
      const val = this.readCellRaw(rangeSheetId, addr);
      if (this.matchCondition(val, condition)) count++;
    });
    return count;
  }
}

function sum(values: number[]): number {
  return values.reduce((a, b) => a + b, 0);
}

function toNumber(val: number | string | boolean): number {
  if (typeof val === 'number') return val;
  if (typeof val === 'boolean') return val ? 1 : 0;
  const num = parseFloat(val);
  if (isNaN(num)) throw new FormulaParseError(VALUE_ERROR);
  return num;
}

function toBoolean(val: number | string | boolean): boolean {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  return String(val).toLowerCase() === 'true';
}

function compareValues(
  left: number | string | boolean,
  right: number | string | boolean,
  op: string
): boolean {
  const ln = typeof left === 'number' ? left : parseFloat(String(left));
  const rn = typeof right === 'number' ? right : parseFloat(String(right));
  const bothNumeric = !isNaN(ln) && !isNaN(rn) && typeof left !== 'boolean' && typeof right !== 'boolean';
  const a = bothNumeric ? ln : left;
  const b = bothNumeric ? rn : right;
  switch (op) {
    case '>': return a > b;
    case '<': return a < b;
    case '>=': return a >= b;
    case '<=': return a <= b;
    case '=': return a === b;
    case '!=': return a !== b;
    default: throw new FormulaParseError(VALUE_ERROR);
  }
}
