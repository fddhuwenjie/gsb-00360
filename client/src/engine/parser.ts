/**
 * 公式词法/语法分析器。
 * 输出 AST 以及公式声明的依赖（单元格引用与范围引用）。
 * 本模块为纯 TypeScript，不依赖 React 或网络层。
 */

export type ASTNode =
  | { type: 'Number'; value: number }
  | { type: 'String'; value: string }
  | { type: 'Boolean'; value: boolean }
  | { type: 'CellRef'; ref: string; sheetToken?: string }
  | { type: 'Range'; startRef: string; endRef: string; sheetToken?: string }
  | { type: 'BinaryOp'; op: string; left: ASTNode; right: ASTNode }
  | { type: 'UnaryOp'; op: string; operand: ASTNode }
  | { type: 'Function'; name: string; args: ASTNode[] };

export interface RawDependency {
  /** 公式中 `X!A1` 的 X 原文（可能是工作表名或 id），未指定则为 undefined */
  sheetToken?: string;
  kind: 'cell' | 'range';
  ref?: string;
  startRef?: string;
  endRef?: string;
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
  private pos = 0;
  private input: string;

  constructor(input: string) {
    this.input = input;
  }

  private peek(): string | null {
    return this.pos < this.input.length ? this.input[this.pos] : null;
  }

  private advance(): string | null {
    return this.pos < this.input.length ? this.input[this.pos++] : null;
  }

  tokenize(): Token[] {
    const tokens: Token[] = [];
    while (this.pos < this.input.length) {
      while (this.peek() && /\s/.test(this.peek()!)) this.advance();
      const ch = this.peek();
      if (ch === null) break;

      if (ch === '"') {
        this.advance();
        let result = '';
        while (this.peek() && this.peek() !== '"') result += this.advance();
        this.advance();
        tokens.push({ type: 'STRING', value: result });
        continue;
      }
      if (/[0-9]/.test(ch)) {
        let result = '';
        while (this.peek() && /[0-9.]/.test(this.peek()!)) result += this.advance();
        tokens.push({ type: 'NUMBER', value: result });
        continue;
      }
      if (/[A-Za-z_]/.test(ch)) {
        let result = '';
        while (this.peek() && /[A-Za-z0-9_]/.test(this.peek()!)) result += this.advance();
        tokens.push({ type: 'IDENTIFIER', value: result });
        continue;
      }
      if (ch === '(' || ch === ')' || ch === ',' || ch === '!' || ch === ':') {
        const type =
          ch === '(' ? 'LPAREN'
          : ch === ')' ? 'RPAREN'
          : ch === ',' ? 'COMMA'
          : ch === '!' ? 'EXCLAMATION'
          : 'COLON';
        tokens.push({ type, value: this.advance()! });
        continue;
      }
      if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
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

class Parser {
  private pos = 0;
  private tokens: Token[];

  constructor(tokens: Token[]) {
    this.tokens = tokens;
  }

  private peek(): Token {
    return this.tokens[this.pos];
  }

  private consume(type: TokenType): Token {
    const token = this.tokens[this.pos++];
    if (token.type !== type) throw new Error('#VALUE!');
    return token;
  }

  parse(): ASTNode {
    const node = this.parseComparison();
    if (this.peek().type !== 'EOF') throw new Error('#VALUE!');
    return node;
  }

  private parseComparison(): ASTNode {
    let left = this.parseAddSub();
    while (this.peek().type === 'OPERATOR' && ['>', '<', '>=', '<=', '=', '!='].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      left = { type: 'BinaryOp', op, left, right: this.parseAddSub() };
    }
    return left;
  }

  private parseAddSub(): ASTNode {
    let left = this.parseMulDiv();
    while (this.peek().type === 'OPERATOR' && ['+', '-'].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      left = { type: 'BinaryOp', op, left, right: this.parseMulDiv() };
    }
    return left;
  }

  private parseMulDiv(): ASTNode {
    let left = this.parseUnary();
    while (this.peek().type === 'OPERATOR' && ['*', '/'].includes(this.peek().value)) {
      const op = this.consume('OPERATOR').value;
      left = { type: 'BinaryOp', op, left, right: this.parseUnary() };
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
      const node = this.parseComparison();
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
          args.push(this.parseComparison());
          while (this.peek().type === 'COMMA') {
            this.consume('COMMA');
            args.push(this.parseComparison());
          }
        }
        this.consume('RPAREN');
        return { type: 'Function', name: identifier, args };
      }
      return this.parseCellOrRange();
    }
    throw new Error('#VALUE!');
  }

  private parseCellOrRange(): ASTNode {
    let sheetToken: string | undefined;

    if (this.tokens[this.pos + 1].type === 'EXCLAMATION') {
      sheetToken = this.peek().value;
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
      return { type: 'Range', startRef, endRef, sheetToken };
    }

    return { type: 'CellRef', ref: startRef, sheetToken };
  }
}

export function parseFormula(formula: string): ASTNode {
  if (!formula.startsWith('=')) throw new Error('#VALUE!');
  const expression = formula.substring(1).trim();
  if (!expression) throw new Error('#VALUE!');
  return new Parser(new Tokenizer(expression).tokenize()).parse();
}

/** 从 AST 中提取全部依赖（保持 sheetToken 原文，由引擎解析为稳定 sheetId）。 */
export function extractDependencies(ast: ASTNode): RawDependency[] {
  const deps: RawDependency[] = [];
  const walk = (node: ASTNode): void => {
    switch (node.type) {
      case 'CellRef':
        deps.push({ kind: 'cell', ref: node.ref, sheetToken: node.sheetToken });
        break;
      case 'Range':
        deps.push({
          kind: 'range',
          startRef: node.startRef,
          endRef: node.endRef,
          sheetToken: node.sheetToken,
        });
        break;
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
    }
  };
  walk(ast);
  return deps;
}
