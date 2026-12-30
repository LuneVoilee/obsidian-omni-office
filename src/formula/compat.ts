import {
  HyperFormula,
  FunctionPlugin,
  FunctionArgumentType as Arg,
  CellError,
  ErrorType,
  SimpleRangeValue,
  EmptyValue,
  type ImplementedFunctions,
} from "hyperformula";
import type { ProcedureAst } from "hyperformula/typings/parser/Ast";
import type { InterpreterState } from "hyperformula/typings/interpreter/InterpreterState";

// Keep user text, quoted sheet identifiers and escaped quotes opaque.
export const quoted = /"(?:[^"]|"")*"|'(?:[^']|'')*'/g;
export function normalize(input: string): string {
  const text = input.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\p{L}_][\p{L}\d_.]*/gu, (word, pos: number) => {
    if (/^["']/.test(word)) return word;
    const tail = input.slice(pos + word.length);
    if (/^\s*\(/.test(tail)) return word.replace(/^_xlfn\.(?:_xlws\.)?/i, "");
    return /^(TRUE|FALSE)$/i.test(word) && !/^\s*!/.test(tail) ? `${word}()` : word;
  });
  // Legacy distribution aliases use an implicit cumulative flag in Excel.
  const flags: Record<string, [number, boolean]> = {
    NORMSDIST: [1, true],
    LOGNORMDIST: [3, true],
    BETADIST: [3, true],
    NEGBINOMDIST: [3, false],
    HYPGEOMDIST: [4, false],
  };
  if (!/DIST\s*\(/i.test(text)) return text;
  const stack: { name: string; args: number }[] = [];
  return text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[(),]/g, (token, pos: number) => {
    if (token === "(")
      stack.push({
        name:
          text
            .slice(0, pos)
            .match(/([A-Z]+)\s*$/i)?.[1]
            ?.toUpperCase() ?? "",
        args: 1,
      });
    if (token === "," && stack.length) stack[stack.length - 1].args++;
    if (token === ")") {
      const frame = stack.pop(),
        flag = frame && flags[frame.name];
      if (frame && flag && frame.args === flag[0]) return flag[1] ? ",TRUE())" : ",FALSE())";
    }
    return token;
  });
}

function wildcard(pattern: string, text: string): boolean {
  const tokens = pattern.match(/~[?*~]|./gu) ?? [];
  let i = 0,
    j = 0,
    star = -1,
    start = 0;
  const chars = Array.from(text);
  while (j < chars.length) {
    const token = tokens[i];
    if (token === "*") {
      star = i++;
      start = j;
    } else if (token === "?" || token?.replace(/^~(?=.)/, "") === chars[j]) {
      i++;
      j++;
    } else if (star >= 0) {
      i = star + 1;
      j = ++start;
    } else return false;
  }
  return tokens.slice(i).every((t) => t === "*");
}

class Compatibility extends FunctionPlugin {
  static implementedFunctions: ImplementedFunctions = {
    ISREF: { method: "reference", parameters: [{ argumentType: Arg.ANY }] },
    MEDIANPOOL: {
      method: "medianPool",
      parameters: [
        { argumentType: Arg.RANGE },
        { argumentType: Arg.INTEGER, minValue: 1 },
        { argumentType: Arg.INTEGER, minValue: 1, optionalArg: true },
      ],
    },
    CONCAT: {
      method: "concatExcel",
      parameters: [{ argumentType: Arg.STRING }],
      repeatLastArgs: 1,
      expandRanges: true,
    },
    XMATCH: {
      method: "xmatch",
      parameters: [
        { argumentType: Arg.SCALAR },
        { argumentType: Arg.RANGE },
        { argumentType: Arg.INTEGER, defaultValue: 0 },
        { argumentType: Arg.INTEGER, defaultValue: 1 },
      ],
    },
  };
  reference(ast: ProcedureAst) {
    if (ast.args.length !== 1) return new CellError(ErrorType.NA);
    return ["CELL_REFERENCE", "CELL_RANGE", "ROW_RANGE", "COLUMN_RANGE"].includes(ast.args[0].type);
  }
  medianPool(ast: ProcedureAst, state: InterpreterState) {
    return this.runFunction(
      ast.args,
      state,
      this.metadata("MEDIANPOOL"),
      (range: SimpleRangeValue, width: number, stride = width) => {
        if (!range.hasOnlyNumbers() || width > Math.min(range.width(), range.height()) || stride > width)
          return new CellError(ErrorType.VALUE);
        const data = range.rawNumbers(),
          out: number[][] = [];
        for (let r = 0; r <= data.length - width; r += stride) {
          const row: number[] = [];
          out.push(row);
          for (let c = 0; c <= range.width() - width; c += stride) {
            const a = data
              .slice(r, r + width)
              .flatMap((line) => line.slice(c, c + width))
              .sort((a, b) => a - b);
            row.push((a[(a.length - 1) >> 1] + a[a.length >> 1]) / 2);
          }
        }
        return SimpleRangeValue.onlyNumbers(out);
      },
    );
  }
  concatExcel(ast: ProcedureAst, state: InterpreterState) {
    return this.runFunction(ast.args, state, this.metadata("CONCAT"), (...parts: string[]) => {
      const text = parts.join("");
      return text.length > 32767 ? new CellError(ErrorType.VALUE) : text;
    });
  }
  xmatch(ast: ProcedureAst, state: InterpreterState) {
    return this.runFunction(
      ast.args,
      state,
      this.metadata("XMATCH"),
      (key: unknown, range: SimpleRangeValue, mode: number, search: number) => {
        if (
          ![0, 1, -1, 2].includes(mode) ||
          ![1, -1, 2, -2].includes(search) ||
          (range.width() > 1 && range.height() > 1)
        )
          return new CellError(ErrorType.VALUE);
        const scalar = (x: unknown) =>
          typeof x === "string"
            ? x.toUpperCase()
            : x === EmptyValue
              ? 0
              : typeof x === "boolean"
                ? x
                : Number(x);
        const target = scalar(key),
          values = range.valuesFromTopLeftCorner();
        let best = -1;
        function check(i: number) {
          const raw = values[i];
          if (raw instanceof CellError) return raw;
          const v = scalar(raw);
          const cmp = v === target ? 0 : v < target ? -1 : 1;
          if (typeof v === typeof target) {
            if (mode === 2 && typeof target === "string" ? wildcard(target, String(v)) : cmp === 0)
              return i + 1;
            if (
              cmp === mode &&
              (best < 0 || (mode === 1 ? v < scalar(values[best]) : v > scalar(values[best])))
            )
              best = i;
          }
          return null;
        }
        if (Math.abs(search) === 2 && mode !== 2) {
          let lo = 0,
            hi = values.length - 1;
          while (lo <= hi) {
            const i = (lo + hi) >> 1,
              hit = check(i);
            if (hit !== null) return hit;
            if (scalar(values[i]) < target === search > 0) lo = i + 1;
            else hi = i - 1;
          }
        } else
          for (let n = 0; n < values.length; n++) {
            const hit = check(search < 0 ? values.length - 1 - n : n);
            if (hit !== null) return hit;
          }
        return best < 0 ? new CellError(ErrorType.NA) : best + 1;
      },
    );
  }
}
export const nativeFunctions = HyperFormula.getRegisteredFunctionNames("enGB");
HyperFormula.registerFunctionPlugin(Compatibility, { enGB: { CONCAT: "CONCAT", XMATCH: "XMATCH" } });
export const functions = new Set(HyperFormula.getRegisteredFunctionNames("enGB"));

// Pinned 3.5.0 estimates the year incorrectly for some December 31 dates.
// Install only on this instance before any formulas are evaluated. No prototype changes.
export function fixDates(hf: HyperFormula, epoch1904: boolean) {
  type DateHelper = { numberToSimpleDate: (n: number) => { year: number; month: number; day: number } };
  const helper = (hf as unknown as { _evaluator: { interpreter: { dateTimeHelper: DateHelper } } })._evaluator
    .interpreter.dateTimeHelper;
  helper.numberToSimpleDate = (value: number) => {
    const n = Math.floor(value);
    if (!epoch1904 && n === 60) return { year: 1900, month: 2, day: 29 };
    const date = new Date(
      (epoch1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, n < 60 ? 31 : 30)) + n * 86400000,
    );
    return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() };
  };
}
