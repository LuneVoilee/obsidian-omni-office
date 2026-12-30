/**
 * Small Excel formula parser used by the host-side formula engine fix.
 *
 * Upstream Office Suite only understands `FUNC(args)` with comma-split raw
 * argument strings, plain `A1` refs and `A1:B2` ranges on the *current* sheet.
 * It cannot parse absolute refs (`$F$4`), sheet-qualified refs
 * (`史实公司表!$A$4:$B$45`, `'Sheet 1'!A1`), unary signs or nested expressions
 * passed as function arguments. This recursive-descent parser produces a
 * small AST that the evaluator walks with full workbook context.
 */

export type BinaryOperator = "=" | "<>" | "<" | ">" | "<=" | ">=" | "&" | "+" | "-" | "*" | "/" | "^";
export type UnaryOperator = "+" | "-" | "%";

export interface NumberNode {
  kind: "number";
  value: number;
}
export interface StringNode {
  kind: "string";
  value: string;
}
export interface BooleanNode {
  kind: "boolean";
  value: boolean;
}
export interface ErrorNode {
  kind: "error";
  code: string;
}
export interface BlankNode {
  kind: "blank";
}
export interface RefNode {
  kind: "ref";
  sheet?: string;
  row: number;
  col: number;
}
export interface RangeNode {
  kind: "range";
  sheet?: string;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}
export interface NameNode {
  kind: "name";
  name: string;
}
export interface UnaryNode {
  kind: "unary";
  op: UnaryOperator;
  operand: FormulaNode;
}
export interface BinaryNode {
  kind: "binary";
  op: BinaryOperator;
  left: FormulaNode;
  right: FormulaNode;
}
export interface FunctionNode {
  kind: "function";
  name: string;
  args: FormulaNode[];
}

export type FormulaNode =
  | NumberNode
  | StringNode
  | BooleanNode
  | ErrorNode
  | BlankNode
  | RefNode
  | RangeNode
  | NameNode
  | UnaryNode
  | BinaryNode
  | FunctionNode;

export class FormulaParseError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "FormulaParseError";
  }
}

type TokenType =
  | "number"
  | "string"
  | "ident"
  | "quoted"
  | "cell"
  | "error"
  | "op"
  | "lparen"
  | "rparen"
  | "comma"
  | "colon"
  | "bang";

interface Token {
  type: TokenType;
  value: string;
  pos: number;
}

const CELL_REF_PATTERN = /^\$?([A-Za-z]{1,3})\$?([0-9]+)/;
const IDENT_PATTERN = /^[\p{L}_][\p{L}\p{N}_.]*/u;
const NUMBER_PATTERN = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const KNOWN_PREFIX_ERRORS = ["#N/A", "#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!"];

function isIdentContinuation(ch: string): boolean {
  return ch !== "" && /[A-Za-z0-9_.$(]/.test(ch);
}

export function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  let pos = 0;
  const length = source.length;

  while (pos < length) {
    const ch = source[pos];
    if (/\s/.test(ch)) {
      pos++;
      continue;
    }

    if (ch === '"') {
      let i = pos + 1;
      let value = "";
      let closed = false;
      while (i < length) {
        if (source[i] === '"') {
          if (source[i + 1] === '"') {
            value += '"';
            i += 2;
            continue;
          }
          closed = true;
          i++;
          break;
        }
        value += source[i];
        i++;
      }
      if (!closed) throw new FormulaParseError("Unterminated string literal");
      tokens.push({ type: "string", value, pos });
      pos = i;
      continue;
    }

    if (ch === "'") {
      let i = pos + 1;
      let value = "";
      let closed = false;
      while (i < length) {
        if (source[i] === "'") {
          if (source[i + 1] === "'") {
            value += "'";
            i += 2;
            continue;
          }
          closed = true;
          i++;
          break;
        }
        value += source[i];
        i++;
      }
      if (!closed) throw new FormulaParseError("Unterminated quoted sheet name");
      tokens.push({ type: "quoted", value, pos });
      pos = i;
      continue;
    }

    if (ch === "#") {
      const upper = source.slice(pos).toUpperCase();
      const matched = KNOWN_PREFIX_ERRORS.find((code) => upper.startsWith(code));
      if (matched) {
        tokens.push({ type: "error", value: matched, pos });
        pos += matched.length;
        continue;
      }
    }

    if (/[0-9]/.test(ch) || (ch === "." && /[0-9]/.test(source[pos + 1] ?? ""))) {
      const match = NUMBER_PATTERN.exec(source.slice(pos));
      if (match) {
        tokens.push({ type: "number", value: match[0], pos });
        pos += match[0].length;
        continue;
      }
    }

    if (ch === "$" || /[A-Za-z]/.test(ch)) {
      const slice = source.slice(pos);
      const cellMatch = CELL_REF_PATTERN.exec(slice);
      if (cellMatch) {
        const end = cellMatch[0].length;
        const next = source[pos + end] ?? "";
        // `LOG10(` also matches the cell pattern; only treat as a reference when
        // it is not the prefix of a longer identifier, a function call, or a
        // sheet qualifier (`Q1!A1` — digits are valid in sheet names).
        if (!isIdentContinuation(next) && next !== "!") {
          tokens.push({ type: "cell", value: cellMatch[0], pos });
          pos += end;
          continue;
        }
      }
    }

    if (/[\p{L}_]/u.test(ch)) {
      const match = IDENT_PATTERN.exec(source.slice(pos));
      if (match) {
        tokens.push({ type: "ident", value: match[0], pos });
        pos += match[0].length;
        continue;
      }
    }

    const two = source.slice(pos, pos + 2);
    if (two === "<=" || two === ">=" || two === "<>") {
      tokens.push({ type: "op", value: two, pos });
      pos += 2;
      continue;
    }

    if ("=<>+-*/^&%".includes(ch)) {
      tokens.push({ type: "op", value: ch, pos });
      pos++;
      continue;
    }
    if (ch === "(") {
      tokens.push({ type: "lparen", value: ch, pos });
      pos++;
      continue;
    }
    if (ch === ")") {
      tokens.push({ type: "rparen", value: ch, pos });
      pos++;
      continue;
    }
    if (ch === ",") {
      tokens.push({ type: "comma", value: ch, pos });
      pos++;
      continue;
    }
    if (ch === ":") {
      tokens.push({ type: "colon", value: ch, pos });
      pos++;
      continue;
    }
    if (ch === "!") {
      tokens.push({ type: "bang", value: ch, pos });
      pos++;
      continue;
    }

    throw new FormulaParseError(`Unexpected character '${ch}' at ${pos}`);
  }

  tokens.push({ type: "ident", value: "", pos });
  return tokens;
}

function parseCellCoordinate(ref: string): { row: number; col: number } {
  const match = /^\$?([A-Za-z]+)\$?([0-9]+)$/.exec(ref);
  if (!match) throw new FormulaParseError(`Invalid cell reference '${ref}'`);
  const letters = match[1].toUpperCase();
  const row = parseInt(match[2], 10) - 1;
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  col -= 1;
  if (row < 0 || col < 0) throw new FormulaParseError(`Invalid cell reference '${ref}'`);
  return { row, col };
}

/** Excel sheet limits (0-based inclusive). Whole-column/row refs use them. */
const MAX_ROW_INDEX = 1048575;
const MAX_COLUMN_INDEX = 16383;

function columnIndex(ref: string): number {
  const letters = ref.replace(/\$/g, "").toUpperCase();
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function firstPos(token: { pos: number }): number {
  return token.pos;
}

class Parser {
  private index = 0;
  private readonly eofPos: number;

  constructor(private readonly tokens: Token[]) {
    this.eofPos = tokens[tokens.length - 1]?.pos ?? 0;
  }

  parse(): FormulaNode {
    const node = this.parseComparison();
    const token = this.peek();
    if (token.value !== "" || token.type !== "ident") {
      throw new FormulaParseError(`Unexpected token '${token.value}' at ${token.pos}`);
    }
    return node;
  }

  private peek(): Token {
    return this.tokens[this.index] ?? { type: "ident", value: "", pos: this.eofPos };
  }

  private next(): Token {
    const token = this.peek();
    this.index++;
    return token;
  }

  private isOp(token: Token, ops: string[]): boolean {
    return token.type === "op" && ops.includes(token.value);
  }

  private parseComparison(): FormulaNode {
    let left = this.parseConcat();
    while (this.isOp(this.peek(), ["=", "<>", "<=", ">=", "<", ">"])) {
      const op = this.next().value as BinaryOperator;
      const right = this.parseConcat();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseConcat(): FormulaNode {
    let left = this.parseAddSub();
    while (this.isOp(this.peek(), ["&"])) {
      this.next();
      const right = this.parseAddSub();
      left = { kind: "binary", op: "&", left, right };
    }
    return left;
  }

  private parseAddSub(): FormulaNode {
    let left = this.parseMulDiv();
    while (this.isOp(this.peek(), ["+", "-"])) {
      const op = this.next().value as BinaryOperator;
      const right = this.parseMulDiv();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parseMulDiv(): FormulaNode {
    let left = this.parsePower();
    while (this.isOp(this.peek(), ["*", "/"])) {
      const op = this.next().value as BinaryOperator;
      const right = this.parsePower();
      left = { kind: "binary", op, left, right };
    }
    return left;
  }

  private parsePower(): FormulaNode {
    let left = this.parseUnary();
    while (this.isOp(this.peek(), ["^"])) {
      this.next();
      const right = this.parseUnary();
      left = { kind: "binary", op: "^", left, right };
    }
    return left;
  }

  private parseUnary(): FormulaNode {
    if (this.isOp(this.peek(), ["+", "-"])) {
      const op = this.next().value as UnaryOperator;
      return { kind: "unary", op, operand: this.parseUnary() };
    }
    let node = this.parsePrimary();
    while (this.isOp(this.peek(), ["%"])) {
      this.next();
      node = { kind: "unary", op: "%", operand: node };
    }
    return node;
  }

  private parsePrimary(): FormulaNode {
    const token = this.peek();

    if (token.type === "number") {
      this.next();
      // Whole-row reference (`1:1`, `2:5`) — rows span every column.
      if (
        /^\d+$/.test(token.value) &&
        this.peek().type === "colon" &&
        this.tokens[this.index + 1]?.type === "number" &&
        /^\d+$/.test(this.tokens[this.index + 1].value)
      ) {
        this.next();
        const second = this.next();
        const r1 = parseInt(token.value, 10) - 1;
        const r2 = parseInt(second.value, 10) - 1;
        if (r1 < 0 || r2 < 0) throw new FormulaParseError(`Invalid row reference at ${firstPos(token)}`);
        return {
          kind: "range",
          sheet: undefined,
          startRow: Math.min(r1, r2),
          startCol: 0,
          endRow: Math.max(r1, r2),
          endCol: MAX_COLUMN_INDEX,
        };
      }
      return { kind: "number", value: parseFloat(token.value) };
    }
    if (token.type === "string") {
      this.next();
      return { kind: "string", value: token.value };
    }
    if (token.type === "error") {
      this.next();
      return { kind: "error", code: token.value };
    }
    if (token.type === "lparen") {
      this.next();
      const inner = this.parseComparison();
      const close = this.next();
      if (close.type !== "rparen") throw new FormulaParseError(`Expected ')' at ${close.pos}`);
      return inner;
    }
    if (token.type === "quoted") {
      this.next();
      const bang = this.next();
      if (bang.type !== "bang") throw new FormulaParseError(`Expected '!' after sheet name at ${bang.pos}`);
      return this.parseReference(token.value);
    }
    if (token.type === "cell") {
      return this.parseReference(undefined);
    }
    if (token.type === "ident") {
      if (token.value === "") throw new FormulaParseError(`Unexpected end of formula at ${token.pos}`);
      // Whole-column reference (`A:A`, `$A:$B`) — a column letter followed by
      // a colon is never a defined name or function in Excel.
      if (/^\$?[A-Za-z]{1,3}$/.test(token.value) && this.tokens[this.index + 1]?.type === "colon") {
        return this.parseReference(undefined);
      }
      const upper = token.value.toUpperCase();
      const nextToken = this.tokens[this.index + 1];
      if (!nextToken || nextToken.type !== "lparen") {
        if ((upper === "TRUE" || upper === "FALSE") && (!nextToken || nextToken.type !== "bang")) {
          this.next();
          return { kind: "boolean", value: upper === "TRUE" };
        }
      }
      this.next();
      const after = this.peek();
      if (after.type === "bang") {
        this.next();
        return this.parseReference(token.value);
      }
      if (after.type === "lparen") {
        this.next();
        const args: FormulaNode[] = [];
        if (this.peek().type !== "rparen") {
          for (;;) {
            if (this.peek().type === "comma" || this.peek().type === "rparen") {
              args.push({ kind: "blank" });
            } else {
              args.push(this.parseComparison());
            }
            if (this.peek().type === "comma") {
              this.next();
              continue;
            }
            break;
          }
        }
        const close = this.next();
        if (close.type !== "rparen") throw new FormulaParseError(`Expected ')' after arguments to ${token.value}`);
        return { kind: "function", name: upper, args };
      }
      return { kind: "name", name: token.value };
    }

    throw new FormulaParseError(`Unexpected token '${token.value}' at ${token.pos}`);
  }

  private parseReference(sheetName: string | undefined): FormulaNode {
    const first = this.next();
    if (first.type === "ident" && /^\$?[A-Za-z]{1,3}$/.test(first.value) && this.peek().type === "colon") {
      this.next();
      const second = this.next();
      if (second.type !== "ident" || !/^\$?[A-Za-z]{1,3}$/.test(second.value)) {
        throw new FormulaParseError(`Expected column reference after ':' at ${second.pos}`);
      }
      const c1 = columnIndex(first.value);
      const c2 = columnIndex(second.value);
      return {
        kind: "range",
        sheet: sheetName,
        startRow: 0,
        startCol: Math.min(c1, c2),
        endRow: MAX_ROW_INDEX,
        endCol: Math.max(c1, c2),
      };
    }
    if (first.type !== "cell") throw new FormulaParseError(`Expected cell reference at ${first.pos}`);
    const start = parseCellCoordinate(first.value);
    if (this.peek().type === "colon") {
      this.next();
      const second = this.next();
      if (second.type !== "cell") throw new FormulaParseError(`Expected cell reference after ':' at ${second.pos}`);
      const end = parseCellCoordinate(second.value);
      return {
        kind: "range",
        sheet: sheetName,
        startRow: Math.min(start.row, end.row),
        startCol: Math.min(start.col, end.col),
        endRow: Math.max(start.row, end.row),
        endCol: Math.max(start.col, end.col),
      };
    }
    return { kind: "ref", sheet: sheetName, row: start.row, col: start.col };
  }
}

export function parseFormula(formula: string): FormulaNode {
  let source = formula.trim();
  if (source.startsWith("=")) source = source.slice(1).trim();
  if (!source) return { kind: "number", value: 0 };
  const tokens = tokenize(source);
  return new Parser(tokens).parse();
}
