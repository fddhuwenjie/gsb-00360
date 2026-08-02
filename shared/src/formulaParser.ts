import { isValidCellRef } from './cellRef';

export type TokenType =
  | 'NUMBER'
  | 'STRING'
  | 'IDENTIFIER'
  | 'SHEET_NAME'
  | 'OPERATOR'
  | 'LPAREN'
  | 'RPAREN'
  | 'COMMA'
  | 'EXCLAMATION'
  | 'COLON'
  | 'EOF';

export interface Token {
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
      if (this.peek() === '\\') {
        this.advance();
        const next = this.advance();
        if (next !== null) result += next;
      } else {
        result += this.advance();
      }
    }
    this.advance();
    return result;
  }

  private readIdentifier(): string {
    let result = '';
    while (this.peek() && /[A-Za-z0-9_.]/.test(this.peek()!)) {
      result += this.advance();
    }
    return result;
  }

  private readQuotedSheetName(): string {
    this.advance();
    let result = '';
    while (this.peek() && this.peek() !== "'") {
      if (this.peek() === "'") {
        this.advance();
        if (this.peek() === "'") {
          result += "'";
          this.advance();
        }
      } else {
        result += this.advance();
      }
    }
    this.advance();
    return result;
  }

  tokenize(): Token[] {
    const tokens: Token[] = [];
    while (this.pos < this.input.length) {
      this.skipWhitespace();
      const ch = this.peek();
      if (ch === null) break;

      if (ch === '"') {
        tokens.push({ type: 'STRING', value: this.readString() });
        continue;
      }
      if (ch === "'") {
        tokens.push({ type: 'SHEET_NAME', value: this.readQuotedSheetName() });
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
      throw new FormulaParseError('#VALUE!', `Unexpected character: ${ch}`);
    }
    tokens.push({ type: 'EOF', value: '' });
    return tokens;
  }
}

export class FormulaParseError extends Error {
  public code: string;
  constructor(code: string, message: string) {
    super(message);
    this.code = code;
    this.name = 'FormulaParseError';
  }
}

export type ASTNode =
  | { type: 'Number'; value: number }
  | { type: 'String'; value: string }
  | { type: 'Boolean'; value: boolean }
  | { type: 'CellRef'; ref: string; sheetName?: string }
  | { type: 'Range'; range: string; sheetName?: string }
  | { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'UnaryOp'; op: string; operand: ASTNode }
  | { type: 'Function'; name: string; args: ASTNode[] };

export interface FormulaParseResult {
  ast: ASTNode;
  dependencies: { sheetName?: string; ref?: string; range?: string }[];
  volatile: boolean;
}

const VOLATILE_FUNCTIONS = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN']);

class Parser {
  private tokens: Token[];
  private pos = 0;
  private deps: FormulaParseResult['dependencies'] = [];
  private volatile = false;

  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos];
  }

  private consume(type: TokenType): Token {
    const token = this.tokens[this.pos++];
    if (token.type !== type) {
      throw new FormulaParseError('#VALUE!', `Expected ${type}, got ${token.type}`);
    }
    return token;
  }

  parse(): FormulaParseResult {
    const ast = this.parseExpression();
    if (this.peek().type !== 'EOF') {
      throw new FormulaParseError('#VALUE!', `Unexpected token: ${this.peek().value}`);
    }
    return { ast, dependencies: this.deps, volatile: this.volatile };
  }

  private parseExpression(): ASTNode {
    return this.parseComparison();
  }

  private parseComparison(): ASTNode {
    let left = this.parseAddSub();
    while (
      this.peek().type === 'OPERATOR' &&
      ['>', '<', '>=', '<=', '=', '!='].includes(this.peek().value)
    ) {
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
      return { type: 'UnaryOp', op: '-', operand: this.parseUnary() };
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
      const upper = token.value.toUpperCase();
      if (upper === 'TRUE') {
        this.consume('IDENTIFIER');
        return { type: 'Boolean', value: true };
      }
      if (upper === 'FALSE') {
        this.consume('IDENTIFIER');
        return { type: 'Boolean', value: false };
      }
      if (this.tokens[this.pos + 1]?.type === 'LPAREN') {
        this.consume('IDENTIFIER');
        if (VOLATILE_FUNCTIONS.has(upper)) {
          this.volatile = true;
        }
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
      return this.parseReference();
    }
    if (token.type === 'SHEET_NAME') {
      return this.parseReference();
    }
    throw new FormulaParseError('#VALUE!', `Unexpected token: ${token.value}`);
  }

  private parseReference(): ASTNode {
    let sheetName: string | undefined;
    const next = this.tokens[this.pos + 1];

    if (this.peek().type === 'SHEET_NAME') {
      sheetName = this.consume('SHEET_NAME').value;
      this.consume('EXCLAMATION');
    } else if (next && next.type === 'EXCLAMATION') {
      sheetName = this.consume('IDENTIFIER').value;
      this.consume('EXCLAMATION');
    }

    const cellToken = this.peek();
    if (cellToken.type !== 'IDENTIFIER' || !/^[A-Za-z]+[0-9]+$/.test(cellToken.value)) {
      throw new FormulaParseError('#REF!', `Invalid cell reference: ${cellToken.value}`);
    }
    const ref = cellToken.value.toUpperCase();
    this.consume('IDENTIFIER');
    if (!isValidCellRef(ref)) {
      throw new FormulaParseError('#REF!', `Cell reference out of bounds: ${ref}`);
    }

    if (this.peek().type === 'COLON') {
      this.consume('COLON');
      const endToken = this.peek();
      if (endToken.type !== 'IDENTIFIER' || !/^[A-Za-z]+[0-9]+$/.test(endToken.value)) {
        throw new FormulaParseError('#REF!', `Invalid range end: ${endToken.value}`);
      }
      const endRef = endToken.value.toUpperCase();
      this.consume('IDENTIFIER');
      if (!isValidCellRef(endRef)) {
        throw new FormulaParseError('#REF!', `Range end out of bounds: ${endRef}`);
      }
      const range = `${ref}:${endRef}`;
      this.deps.push({ sheetName, range });
      return { type: 'Range', range, sheetName };
    }

    this.deps.push({ sheetName, ref });
    return { type: 'CellRef', ref, sheetName };
  }
}

export function parseFormula(formula: string): FormulaParseResult {
  if (!formula.startsWith('=')) {
    throw new FormulaParseError('#VALUE!', 'Not a formula');
  }
  const expression = formula.substring(1).trim();
  if (!expression) {
    throw new FormulaParseError('#VALUE!', 'Empty formula');
  }
  const tokenizer = new Tokenizer(expression);
  const tokens = tokenizer.tokenize();
  const parser = new Parser(tokens);
  return parser.parse();
}
