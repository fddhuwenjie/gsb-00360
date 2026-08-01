import type { Sheet } from '../types';
import { positionToCellRef, parseRange, getRangeCells, isValidCellRef } from './cellUtils';

export interface FormulaEngineContext {
  sheets: Sheet[];
  currentSheetId: string;
}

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
  private pos: number = 0;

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
    while (this.peek() && /\s/.test(this.peek()!)) {
      this.advance();
    }
  }

  private readNumber(): string {
    let result = '';
    while (this.peek() && /[0-9.]/.test(this.peek()!)) {
      result += this.advance();
    }
    return result;
  }

  private readString(): string {
    this.advance();
    let result = '';
    while (this.peek() && this.peek() !== '"') {
      result += this.advance();
    }
    this.advance();
    return result;
  }

  private readIdentifier(): string {
    let result = '';
    while (this.peek() && /[A-Za-z0-9_]/.test(this.peek()!)) {
      result += this.advance();
    }
    return result;
  }

  public tokenize(): Token[] {
    const tokens: Token[] = [];

    while (this.pos < this.input.length) {
      this.skipWhitespace();
      const ch = this.peek();

      if (ch === null) break;

      if (ch === '"') {
        tokens.push({ type: 'STRING', value: this.readString() });
        continue;
      }

      if (/[0-9]/.test(ch)) {
        tokens.push({ type: 'NUMBER', value: this.readNumber() });
        continue;
      }

      if (/[A-Za-z_]/.test(ch)) {
        tokens.push({ type: 'IDENTIFIER', value: this.readIdentifier() });
        continue;
      }

      if (ch === '(') {
        tokens.push({ type: 'LPAREN', value: this.advance()! });
        continue;
      }

      if (ch === ')') {
        tokens.push({ type: 'RPAREN', value: this.advance()! });
        continue;
      }

      if (ch === ',') {
        tokens.push({ type: 'COMMA', value: this.advance()! });
        continue;
      }

      if (ch === '!') {
        tokens.push({ type: 'EXCLAMATION', value: this.advance()! });
        continue;
      }

      if (ch === ':') {
        tokens.push({ type: 'COLON', value: this.advance()! });
        continue;
      }

      if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
        tokens.push({ type: 'OPERATOR', value: this.advance()! });
        continue;
      }

      if (ch === '>' || ch === '<' || ch === '=' || ch === '!') {
        let op = this.advance()!;
        if (this.peek() === '=') {
          op += this.advance()!;
        }
        tokens.push({ type: 'OPERATOR', value: op });
        continue;
      }

      throw new Error(`#VALUE!`);
    }

    tokens.push({ type: 'EOF', value: '' });
    return tokens;
  }
}

type ASTNode =
  | { type: 'Number'; value: number }
  | { type: 'String'; value: string }
  | { type: 'Boolean'; value: boolean }
  | { type: 'CellRef'; ref: string; sheetId?: string }
  | { type: 'Range'; range: string; sheetId?: string }
  | { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'UnaryOp'; op: string; operand: ASTNode }
  | { type: 'Function'; name: string; args: ASTNode[] };

class Parser {
  private tokens: Token[];
  private pos: number = 0;

  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos];
  }

  private consume(type: TokenType, expected?: string): Token {
    const token = this.tokens[this.pos++];
    if (token.type !== type || (expected && token.value !== expected)) {
      throw new Error(`#VALUE!`);
    }
    return token;
  }

  public parse(): ASTNode {
    const node = this.parseExpression();
    if (this.peek().type !== 'EOF') {
      throw new Error(`#VALUE!`);
    }
    return node;
  }

  private parseExpression(): ASTNode {
    return this.parseComparison();
  }

  private parseComparison(): ASTNode {
    let left = this.parseAddSub();

    while (this.peek().type === 'OPERATOR' && ['>', '<', '>=', '<=', '=', '!='].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      const right = this.parseAddSub();
      left = { type: 'BinaryOp', op, left, right };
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
    if (this.peek().type === 'OPERATOR' && this.peek().value === '-') {
      this.consume('OPERATOR');
      const operand = this.parseUnary();
      return { type: 'UnaryOp', op: '-', operand };
    }
    if (this.peek().type === 'OPERATOR' && this.peek().value === '+') {
      this.consume('OPERATOR');
      return this.parseUnary();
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
      const identifier = token.value.toUpperCase();

      if (identifier === 'TRUE') {
        this.consume('IDENTIFIER');
        return { type: 'Boolean', value: true };
      }

      if (identifier === 'FALSE') {
        this.consume('IDENTIFIER');
        return { type: 'Boolean', value: false };
      }

      if (this.tokens[this.pos + 1].type === 'LPAREN') {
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
        return { type: 'Function', name: identifier, args };
      }

      return this.parseCellOrRange();
    }

    throw new Error(`#VALUE!`);
  }

  private parseCellOrRange(): ASTNode {
    const firstToken = this.peek();
    let sheetId: string | undefined;

    if (this.tokens[this.pos + 1].type === 'EXCLAMATION') {
      sheetId = firstToken.value;
      this.consume('IDENTIFIER');
      this.consume('EXCLAMATION');
    }

    const cellToken = this.peek();
    if (cellToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(cellToken.value)) {
      throw new Error(`#REF!`);
    }

    const cellRef = cellToken.value.toUpperCase();
    this.consume('IDENTIFIER');

    if (!isValidCellRef(cellRef)) {
      throw new Error(`#REF!`);
    }

    if (this.peek().type === 'COLON') {
      this.consume('COLON');
      const endToken = this.peek();
      if (endToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(endToken.value)) {
        throw new Error(`#REF!`);
      }
      const endRef = endToken.value.toUpperCase();
      this.consume('IDENTIFIER');

      if (!isValidCellRef(endRef)) {
        throw new Error(`#REF!`);
      }

      const range = `${cellRef}:${endRef}`;
      return { type: 'Range', range, sheetId };
    }

    return { type: 'CellRef', ref: cellRef, sheetId };
  }
}

export class FormulaEngine {
  private context: FormulaEngineContext;
  private visitStack: string[] = [];

  constructor(context: FormulaEngineContext) {
    this.context = context;
  }

  public evaluate(formula: string, currentCellRef: string): { value: string; error?: string } {
    try {
      if (!formula.startsWith('=')) {
        return { value: formula };
      }

      const expression = formula.substring(1).trim();
      if (!expression) {
        return { value: '', error: '#VALUE!' };
      }

      const tokenizer = new Tokenizer(expression);
      const tokens = tokenizer.tokenize();

      const parser = new Parser(tokens);
      const ast = parser.parse();

      let fullCurrentRef: string;
      if (currentCellRef.includes('!')) {
        fullCurrentRef = currentCellRef;
      } else {
        fullCurrentRef = `${this.context.currentSheetId}!${currentCellRef}`;
      }
      
      if (this.visitStack.includes(fullCurrentRef)) {
        return { value: '', error: '#CIRCULAR!' };
      }

      this.visitStack.push(fullCurrentRef);

      try {
        const result = this.evaluateAST(ast);
        return { value: String(result) };
      } finally {
        this.visitStack.pop();
      }
    } catch (e) {
      const error = e instanceof Error ? e.message : '#VALUE!';
      return { value: '', error };
    }
  }

  private evaluateAST(node: ASTNode): number | string | boolean {
    switch (node.type) {
      case 'Number':
        return node.value;
      case 'String':
        return node.value;
      case 'Boolean':
        return node.value;
      case 'CellRef':
        return this.evaluateCellRef(node.ref, node.sheetId);
      case 'Range':
        return this.evaluateRange(node.range, node.sheetId);
      case 'UnaryOp': {
        const val = this.evaluateAST(node.operand);
        if (typeof val !== 'number') {
          throw new Error('#VALUE!');
        }
        return node.op === '-' ? -val : val;
      }
      case 'BinaryOp':
        return this.evaluateBinaryOp(node);
      case 'Function':
        return this.evaluateFunction(node);
    }
  }

  private evaluateBinaryOp(node: { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }): number | boolean {
    const left = this.evaluateAST(node.left);
    const right = this.evaluateAST(node.right);

    if (['>', '<', '>=', '<=', '=', '!='].includes(node.op)) {
      return this.evaluateComparison(left, right, node.op);
    }

    const leftNum = this.toNumber(left);
    const rightNum = this.toNumber(right);

    switch (node.op) {
      case '+':
        return leftNum + rightNum;
      case '-':
        return leftNum - rightNum;
      case '*':
        return leftNum * rightNum;
      case '/':
        if (rightNum === 0) {
          throw new Error('#DIV/0!');
        }
        return leftNum / rightNum;
      default:
        throw new Error('#VALUE!');
    }
  }

  private evaluateComparison(left: number | string | boolean, right: number | string | boolean, op: string): boolean {
    switch (op) {
      case '>':
        return left > right;
      case '<':
        return left < right;
      case '>=':
        return left >= right;
      case '<=':
        return left <= right;
      case '=':
        return left === right;
      case '!=':
        return left !== right;
      default:
        throw new Error('#VALUE!');
    }
  }

  private evaluateFunction(node: { type: 'Function'; name: string; args: ASTNode[] }): number | string {
    const funcName = node.name.toUpperCase();

    switch (funcName) {
      case 'SUM':
        return this.evaluateSum(node.args);
      case 'AVERAGE':
        return this.evaluateAverage(node.args);
      case 'MAX':
        return this.evaluateMax(node.args);
      case 'MIN':
        return this.evaluateMin(node.args);
      case 'COUNT':
        return this.evaluateCount(node.args);
      case 'IF':
        return this.evaluateIf(node.args);
      case 'VLOOKUP':
        return this.evaluateVLookup(node.args);
      case 'CONCATENATE':
        return this.evaluateConcatenate(node.args);
      case 'LEFT':
        return this.evaluateLeft(node.args);
      case 'RIGHT':
        return this.evaluateRight(node.args);
      case 'MID':
        return this.evaluateMid(node.args);
      case 'TODAY':
        return this.evaluateToday(node.args);
      case 'ROUND':
        return this.evaluateRound(node.args);
      case 'SUMIF':
        return this.evaluateSumIf(node.args);
      case 'COUNTIF':
        return this.evaluateCountIf(node.args);
      default:
        throw new Error('#NAME?');
    }
  }

  private getRangeValues(range: string, sheetId?: string): number[] {
    const sheet = this.getSheet(sheetId);
    const cells = getRangeCells(range);
    const values: number[] = [];

    for (const cellRef of cells) {
      const fullRef = sheetId ? `${sheetId}!${cellRef}` : `${this.context.currentSheetId}!${cellRef}`;
      
      if (this.visitStack.includes(fullRef)) {
        throw new Error('#CIRCULAR!');
      }

      const cell = sheet.cells[cellRef];
      if (cell) {
        if (cell.formula) {
          this.visitStack.push(fullRef);
          try {
            const tokenizer = new Tokenizer(cell.formula.substring(1).trim());
            const tokens = tokenizer.tokenize();
            const parser = new Parser(tokens);
            const ast = parser.parse();
            const result = this.evaluateAST(ast);
            const num = this.toNumber(result);
            if (!isNaN(num)) {
              values.push(num);
            }
          } finally {
            this.visitStack.pop();
          }
        } else {
          const num = parseFloat(cell.value);
          if (!isNaN(num)) {
            values.push(num);
          }
        }
      }
    }

    return values;
  }

  private evaluateSum(args: ASTNode[]): number {
    if (args.length !== 1) {
      throw new Error('#VALUE!');
    }

    const arg = args[0];
    if (arg.type === 'Range') {
      const values = this.getRangeValues(arg.range, arg.sheetId);
      return values.reduce((sum, v) => sum + v, 0);
    }

    const val = this.evaluateAST(arg);
    return this.toNumber(val);
  }

  private evaluateAverage(args: ASTNode[]): number {
    if (args.length !== 1) {
      throw new Error('#VALUE!');
    }

    const arg = args[0];
    if (arg.type === 'Range') {
      const values = this.getRangeValues(arg.range, arg.sheetId);
      if (values.length === 0) {
        return 0;
      }
      return values.reduce((sum, v) => sum + v, 0) / values.length;
    }

    const val = this.evaluateAST(arg);
    return this.toNumber(val);
  }

  private evaluateMax(args: ASTNode[]): number {
    if (args.length !== 1) {
      throw new Error('#VALUE!');
    }

    const arg = args[0];
    if (arg.type === 'Range') {
      const values = this.getRangeValues(arg.range, arg.sheetId);
      if (values.length === 0) {
        return 0;
      }
      return Math.max(...values);
    }

    const val = this.evaluateAST(arg);
    return this.toNumber(val);
  }

  private evaluateMin(args: ASTNode[]): number {
    if (args.length !== 1) {
      throw new Error('#VALUE!');
    }

    const arg = args[0];
    if (arg.type === 'Range') {
      const values = this.getRangeValues(arg.range, arg.sheetId);
      if (values.length === 0) {
        return 0;
      }
      return Math.min(...values);
    }

    const val = this.evaluateAST(arg);
    return this.toNumber(val);
  }

  private evaluateCount(args: ASTNode[]): number {
    if (args.length !== 1) {
      throw new Error('#VALUE!');
    }

    const arg = args[0];
    if (arg.type === 'Range') {
      const values = this.getRangeValues(arg.range, arg.sheetId);
      return values.length;
    }

    const val = this.evaluateAST(arg);
    const num = parseFloat(String(val));
    return isNaN(num) ? 0 : 1;
  }

  private evaluateIf(args: ASTNode[]): number | string {
    if (args.length !== 3) {
      throw new Error('#VALUE!');
    }

    const condition = this.evaluateAST(args[0]);
    const conditionBool = this.toBoolean(condition);

    if (conditionBool) {
      const result = this.evaluateAST(args[1]);
      return typeof result === 'boolean' ? (result ? 1 : 0) : result;
    } else {
      const result = this.evaluateAST(args[2]);
      return typeof result === 'boolean' ? (result ? 1 : 0) : result;
    }
  }

  private evaluateVLookup(args: ASTNode[]): number | string {
    if (args.length < 3 || args.length > 4) {
      throw new Error('#VALUE!');
    }

    const lookupValue = this.evaluateAST(args[0]);
    const lookupStr = String(lookupValue);
    
    if (args[1].type !== 'Range') {
      throw new Error('#VALUE!');
    }

    const range = args[1].range;
    const sheetId = args[1].sheetId;
    const colIndex = this.toNumber(this.evaluateAST(args[2]));
    const rangeLookup = args.length === 4 ? this.toBoolean(this.evaluateAST(args[3])) : true;
    const isExactMatch = !rangeLookup;

    if (colIndex < 1) {
      throw new Error('#VALUE!');
    }

    const sheet = this.getSheet(sheetId);
    const parsedRange = parseRange(range);

    const rangeColCount = parsedRange.endCol - parsedRange.startCol + 1;
    if (colIndex > rangeColCount) {
      throw new Error('#REF!');
    }

    const lookupCol = parsedRange.startCol;
    const resultCol = parsedRange.startCol + colIndex - 1;

    let bestMatchRow = -1;
    let bestMatchNumValue = -Infinity;

    for (let row = parsedRange.startRow; row <= parsedRange.endRow; row++) {
      const lookupCellRef = positionToCellRef(row, lookupCol);
      const cellValue = this.getCellValue(sheet, lookupCellRef, sheetId);

      if (isExactMatch) {
        if (cellValue === lookupStr) {
          return this.getResultValue(sheet, row, resultCol, sheetId);
        }
      } else {
        const numCellValue = parseFloat(cellValue);
        const numLookupValue = parseFloat(lookupStr);
        if (!isNaN(numCellValue) && !isNaN(numLookupValue) && numCellValue <= numLookupValue) {
          if (numCellValue > bestMatchNumValue) {
            bestMatchNumValue = numCellValue;
            bestMatchRow = row;
          }
        }
      }
    }

    if (!isExactMatch && bestMatchRow >= 0) {
      return this.getResultValue(sheet, bestMatchRow, resultCol, sheetId);
    }

    return '#N/A';
  }

  private getCellValue(sheet: Sheet, cellRef: string, sheetId?: string): string {
    const cell = sheet.cells[cellRef];
    if (!cell) return '';
    if (cell.formula) {
      const result = this.evaluateCellRef(cellRef, sheetId);
      return String(result);
    }
    return cell.value;
  }

  private getResultValue(sheet: Sheet, row: number, resultCol: number, sheetId?: string): number | string {
    const resultCellRef = positionToCellRef(row, resultCol);
    const cell = sheet.cells[resultCellRef];
    if (!cell) return '';
    if (cell.formula) {
      const result = this.evaluateCellRef(resultCellRef, sheetId);
      const numResult = parseFloat(String(result));
      return isNaN(numResult) ? String(result) : numResult;
    }
    const numResult = parseFloat(cell.value);
    return isNaN(numResult) ? cell.value : numResult;
  }

  private evaluateConcatenate(args: ASTNode[]): string {
    if (args.length === 0) {
      throw new Error('#VALUE!');
    }

    let result = '';
    for (const arg of args) {
      const value = this.evaluateAST(arg);
      result += String(value);
    }
    return result;
  }

  private evaluateLeft(args: ASTNode[]): string {
    if (args.length !== 2) {
      throw new Error('#VALUE!');
    }

    const text = String(this.evaluateAST(args[0]));
    const length = this.toNumber(this.evaluateAST(args[1]));
    
    if (length < 0) {
      throw new Error('#VALUE!');
    }

    return text.substring(0, Math.floor(length));
  }

  private evaluateRight(args: ASTNode[]): string {
    if (args.length !== 2) {
      throw new Error('#VALUE!');
    }

    const text = String(this.evaluateAST(args[0]));
    const length = this.toNumber(this.evaluateAST(args[1]));
    
    if (length < 0) {
      throw new Error('#VALUE!');
    }

    const start = Math.max(0, text.length - Math.floor(length));
    return text.substring(start);
  }

  private evaluateMid(args: ASTNode[]): string {
    if (args.length !== 3) {
      throw new Error('#VALUE!');
    }

    const text = String(this.evaluateAST(args[0]));
    const start = this.toNumber(this.evaluateAST(args[1]));
    const length = this.toNumber(this.evaluateAST(args[2]));
    
    if (start < 1 || length < 0) {
      throw new Error('#VALUE!');
    }

    return text.substring(Math.floor(start) - 1, Math.floor(start) - 1 + Math.floor(length));
  }

  private evaluateToday(args: ASTNode[]): string {
    if (args.length !== 0) {
      throw new Error('#VALUE!');
    }

    const today = new Date();
    const year = today.getFullYear();
    const month = String(today.getMonth() + 1).padStart(2, '0');
    const day = String(today.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
  }

  private evaluateRound(args: ASTNode[]): number {
    if (args.length !== 2) {
      throw new Error('#VALUE!');
    }

    const number = this.toNumber(this.evaluateAST(args[0]));
    const decimals = this.toNumber(this.evaluateAST(args[1]));

    const factor = Math.pow(10, Math.floor(decimals));
    return Math.round(number * factor) / factor;
  }

  private matchCondition(cellValue: string | number, condition: string): boolean {
    const match = condition.match(/^(>=|<=|>|<|=|!=)?(.*)$/);
    if (!match) return false;

    const operator = match[1] || '=';
    const criteria = match[2];

    const numValue = parseFloat(String(cellValue));
    const numCriteria = parseFloat(criteria);

    const hasWildcard = criteria.includes('*') || criteria.includes('?');
    
    if (hasWildcard) {
      const regexPattern = criteria
        .replace(/\./g, '\\.')
        .replace(/\*/g, '.*')
        .replace(/\?/g, '.');
      const regex = new RegExp(`^${regexPattern}$`, 'i');
      return regex.test(String(cellValue));
    }

    if (!isNaN(numValue) && !isNaN(numCriteria)) {
      switch (operator) {
        case '>':
          return numValue > numCriteria;
        case '<':
          return numValue < numCriteria;
        case '>=':
          return numValue >= numCriteria;
        case '<=':
          return numValue <= numCriteria;
        case '=':
          return numValue === numCriteria;
        case '!=':
          return numValue !== numCriteria;
        default:
          return numValue === numCriteria;
      }
    }

    return String(cellValue).toLowerCase() === criteria.toLowerCase();
  }

  private evaluateSumIf(args: ASTNode[]): number {
    if (args.length < 2 || args.length > 3) {
      throw new Error('#VALUE!');
    }

    if (args[0].type !== 'Range') {
      throw new Error('#VALUE!');
    }

    const range = args[0].range;
    const sheetId = args[0].sheetId;
    const condition = String(this.evaluateAST(args[1]));
    
    let sumRange = range;
    let sumSheetId = sheetId;
    
    if (args.length === 3) {
      if (args[2].type !== 'Range') {
        throw new Error('#VALUE!');
      }
      sumRange = args[2].range;
      sumSheetId = args[2].sheetId;
    }

    const sheet = this.getSheet(sheetId);
    const sumSheet = this.getSheet(sumSheetId);
    
    const rangeCells = getRangeCells(range);
    const sumCells = getRangeCells(sumRange);
    
    let sum = 0;
    
    for (let i = 0; i < Math.min(rangeCells.length, sumCells.length); i++) {
      const cellRef = rangeCells[i];
      const sumCellRef = sumCells[i];
      
      const cell = sheet.cells[cellRef];
      const cellValue = cell ? (cell.formula ? this.evaluateCellRef(cellRef, sheetId) : cell.value) : '';
      
      if (this.matchCondition(cellValue, condition)) {
        const sumCell = sumSheet.cells[sumCellRef];
        const sumValue = sumCell ? (sumCell.formula ? this.evaluateCellRef(sumCellRef, sumSheetId) : sumCell.value) : '';
        const num = parseFloat(String(sumValue));
        if (!isNaN(num)) {
          sum += num;
        }
      }
    }
    
    return sum;
  }

  private evaluateCountIf(args: ASTNode[]): number {
    if (args.length !== 2) {
      throw new Error('#VALUE!');
    }

    if (args[0].type !== 'Range') {
      throw new Error('#VALUE!');
    }

    const range = args[0].range;
    const sheetId = args[0].sheetId;
    const condition = String(this.evaluateAST(args[1]));

    const sheet = this.getSheet(sheetId);
    const cells = getRangeCells(range);
    
    let count = 0;
    
    for (const cellRef of cells) {
      const cell = sheet.cells[cellRef];
      const cellValue = cell ? (cell.formula ? this.evaluateCellRef(cellRef, sheetId) : cell.value) : '';
      
      if (this.matchCondition(cellValue, condition)) {
        count++;
      }
    }
    
    return count;
  }

  private evaluateCellRef(ref: string, sheetId?: string): number | string {
    const sheet = this.getSheet(sheetId);
    const fullRef = sheetId ? `${sheetId}!${ref}` : `${this.context.currentSheetId}!${ref}`;

    if (this.visitStack.includes(fullRef)) {
      throw new Error('#CIRCULAR!');
    }

    const cell = sheet.cells[ref];
    if (!cell) {
      return 0;
    }

    if (cell.formula) {
      this.visitStack.push(fullRef);
      try {
        const tokenizer = new Tokenizer(cell.formula.substring(1).trim());
        const tokens = tokenizer.tokenize();
        const parser = new Parser(tokens);
        const ast = parser.parse();
        const result = this.evaluateAST(ast);
        if (typeof result === 'number') {
          return result;
        }
        const num = parseFloat(String(result));
        return isNaN(num) ? String(result) : num;
      } finally {
        this.visitStack.pop();
      }
    }

    const num = parseFloat(cell.value);
    return isNaN(num) ? cell.value : num;
  }

  private evaluateRange(range: string, sheetId?: string): number {
    const values = this.getRangeValues(range, sheetId);
    return values.length > 0 ? values[0] : 0;
  }

  private getSheet(sheetId?: string): Sheet {
    const id = sheetId || this.context.currentSheetId;
    const sheet = this.context.sheets.find(s => s.id === id || s.name === id);
    if (!sheet) {
      throw new Error('#REF!');
    }
    return sheet;
  }

  private toNumber(val: number | string | boolean): number {
    if (typeof val === 'number') {
      return val;
    }
    if (typeof val === 'boolean') {
      return val ? 1 : 0;
    }
    const num = parseFloat(val);
    if (isNaN(num)) {
      throw new Error('#VALUE!');
    }
    return num;
  }

  private toBoolean(val: number | string | boolean): boolean {
    if (typeof val === 'boolean') {
      return val;
    }
    if (typeof val === 'number') {
      return val !== 0;
    }
    return val.toLowerCase() === 'true';
  }
}
