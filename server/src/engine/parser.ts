/**
 * Pure-TypeScript formula parser and dependency extractor.
 *
 * This module is intentionally free of any React or network imports so it can
 * run identically in the browser, on the server, and inside tests. It produces
 * an AST plus the precise set of cell dependencies (single cells and ranges,
 * including cross-sheet references) that a formula reads.
 */

import { expandRange, makeKey, NodeKey } from './address';

export type TokenType =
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
    this.advance(); // opening quote
    let result = '';
    while (this.peek() && this.peek() !== '"') {
      result += this.advance();
    }
    this.advance(); // closing quote
    return result;
  }

  private readIdentifier(): string {
    let result = '';
    while (this.peek() && /[A-Za-z0-9_\u4e00-\u9fa5]/.test(this.peek()!)) {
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
      if (/[A-Za-z_\u4e00-\u9fa5]/.test(ch)) {
        tokens.push({ type: 'IDENTIFIER', value: this.readIdentifier() });
        continue;
      }
      if (ch === '(') { tokens.push({ type: 'LPAREN', value: this.advance()! }); continue; }
      if (ch === ')') { tokens.push({ type: 'RPAREN', value: this.advance()! }); continue; }
      if (ch === ',') { tokens.push({ type: 'COMMA', value: this.advance()! }); continue; }
      if (ch === '!') { tokens.push({ type: 'EXCLAMATION', value: this.advance()! }); continue; }
      if (ch === ':') { tokens.push({ type: 'COLON', value: this.advance()! }); continue; }
      if (ch === '+' || ch === '-' || ch === '*' || ch === '/' || ch === '&') {
        tokens.push({ type: 'OPERATOR', value: this.advance()! });
        continue;
      }
      if (ch === '>' || ch === '<' || ch === '=') {
        let op = this.advance()!;
        if (this.peek() === '=') op += this.advance()!;
        tokens.push({ type: 'OPERATOR', value: op });
        continue;
      }
      throw new Error('#VALUE!');
    }
    tokens.push({ type: 'EOF', value: '' });
    return tokens;
  }
}

export type ASTNode =
  | { type: 'Number'; value: number }
  | { type: 'String'; value: string }
  | { type: 'Boolean'; value: boolean }
  | { type: 'CellRef'; ref: string; sheetName?: string }
  | { type: 'Range'; start: string; end: string; sheetName?: string }
  | { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'UnaryOp'; op: string; operand: ASTNode }
  | { type: 'Function'; name: string; args: ASTNode[] };

class Parser {
  private tokens: Token[];
  private pos = 0;

  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos];
  }

  private consume(type: TokenType, expected?: string): Token {
    const token = this.tokens[this.pos++];
    if (token.type !== type || (expected && token.value !== expected)) {
      throw new Error('#VALUE!');
    }
    return token;
  }

  public parse(): ASTNode {
    const node = this.parseExpression();
    if (this.peek().type !== 'EOF') {
      throw new Error('#VALUE!');
    }
    return node;
  }

  private parseExpression(): ASTNode {
    return this.parseComparison();
  }

  private parseComparison(): ASTNode {
    let left = this.parseConcat();
    while (
      this.peek().type === 'OPERATOR' &&
      ['>', '<', '>=', '<=', '=', '<>'].includes(this.peek().value)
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
      if (upper === 'TRUE') { this.consume('IDENTIFIER'); return { type: 'Boolean', value: true }; }
      if (upper === 'FALSE') { this.consume('IDENTIFIER'); return { type: 'Boolean', value: false }; }

      // Function call: IDENTIFIER immediately followed by '('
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
        return { type: 'Function', name: upper, args };
      }
      return this.parseCellOrRange();
    }
    throw new Error('#VALUE!');
  }

  private parseCellOrRange(): ASTNode {
    const firstToken = this.peek();
    let sheetName: string | undefined;

    // Sheet-qualified reference: `Sheet2!A1`
    if (this.tokens[this.pos + 1]?.type === 'EXCLAMATION') {
      sheetName = firstToken.value;
      this.consume('IDENTIFIER');
      this.consume('EXCLAMATION');
    }

    const cellToken = this.peek();
    if (cellToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(cellToken.value)) {
      throw new Error('#REF!');
    }
    const startRef = cellToken.value.toUpperCase();
    this.consume('IDENTIFIER');

    if (this.peek().type === 'COLON') {
      this.consume('COLON');
      const endToken = this.peek();
      if (endToken.type !== 'IDENTIFIER' || !/^[A-Z]+[0-9]+$/i.test(endToken.value)) {
        throw new Error('#REF!');
      }
      const endRef = endToken.value.toUpperCase();
      this.consume('IDENTIFIER');
      return { type: 'Range', start: startRef, end: endRef, sheetName };
    }
    return { type: 'CellRef', ref: startRef, sheetName };
  }
}

const VOLATILE_FUNCTIONS = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN']);

export interface ParseResult {
  ast: ASTNode;
  /** Whether this formula transitively invokes a volatile function. */
  volatile: boolean;
}

/** Parse a formula body (WITHOUT the leading '='). Throws on syntax errors. */
export function parseFormula(body: string): ParseResult {
  const tokens = new Tokenizer(body).tokenize();
  const ast = new Parser(tokens).parse();
  return { ast, volatile: astIsVolatile(ast) };
}

function astIsVolatile(node: ASTNode): boolean {
  switch (node.type) {
    case 'Function':
      if (VOLATILE_FUNCTIONS.has(node.name)) return true;
      return node.args.some(astIsVolatile);
    case 'BinaryOp':
      return astIsVolatile(node.left) || astIsVolatile(node.right);
    case 'UnaryOp':
      return astIsVolatile(node.operand);
    default:
      return false;
  }
}

/**
 * Resolve a sheet name that appears in a formula to a stable sheetId.
 * Names are matched case-insensitively; unknown names fall back to being
 * treated as a stable id directly (so tests can reference ids by name too).
 */
export type SheetNameResolver = (nameOrId: string) => string | undefined;

/**
 * Extract the full set of dependency node keys a formula reads, using stable
 * `sheetId::address` keys. `defaultSheetId` is the sheet owning the formula
 * (used for unqualified references).
 */
export function extractDependencies(
  ast: ASTNode,
  defaultSheetId: string,
  resolveSheet: SheetNameResolver
): Set<NodeKey> {
  const deps = new Set<NodeKey>();

  const resolve = (sheetName: string | undefined): string => {
    if (!sheetName) return defaultSheetId;
    return resolveSheet(sheetName) ?? sheetName;
  };

  const walk = (node: ASTNode): void => {
    switch (node.type) {
      case 'CellRef': {
        const sheetId = resolve(node.sheetName);
        deps.add(makeKey(sheetId, node.ref));
        break;
      }
      case 'Range': {
        const sheetId = resolve(node.sheetName);
        for (const addr of expandRange(node.start, node.end)) {
          deps.add(makeKey(sheetId, addr));
        }
        break;
      }
      case 'BinaryOp':
        walk(node.left);
        walk(node.right);
        break;
      case 'UnaryOp':
        walk(node.operand);
        break;
      case 'Function':
        node.args.forEach(walk);
        break;
      default:
        break;
    }
  };

  walk(ast);
  return deps;
}
