import test from "node:test";
import assert from "node:assert/strict";
import { loadSource } from "./bundle.mjs";
const { FormulaSession, lifecycle } = await loadSource("src/formula/adapter.ts");
const { nativeFunctions, normalize } = await loadSource("src/formula/compat.ts");
const book = () => ({
  activeSheetIndex: 0,
  sheets: [{ name: "Data", id: "s", rowCount: 40, colCount: 26, cells: {}, rowHeights: {}, colWidths: {} }],
});
// Explicit mathematical identities and small fixtures, independent of the implementation.
const cases = new Map();
function check(names, args, expected) {
  for (const n of names.split(" ")) cases.set(n, [`=${n}(${args})`, expected]);
}
const yes = true,
  no = false,
  pi = Math.PI,
  e = Math.E;
check("OFFSET", "A1,1,0", 2);
check("ABS", "-3", 3);
check("ADDRESS", "1,1", "$A$1");
check("ARRAYFORMULA VSTACK HSTACK UNIQUE TRANSPOSE SORT", "A1:A1", 1);
check("ARRAY_CONSTRAIN", "A1:A3,1,1", 1);
check("FILTER", "A1:A1,B1:B1", 1);
check("BITLSHIFT", "2,1", 4);
check("BITRSHIFT", "2,1", 1);
check("BITAND", "3,2", 2);
check("BITOR", "3,2", 3);
check("BITXOR", "3,2", 1);
check("TRUE", "", yes);
check("FALSE", "", no);
check("IFS", "TRUE,7,FALSE,8", 7);
check("IF", "TRUE,7,8", 7);
check("AND OR XOR", "TRUE", yes);
check("NOT", "FALSE", yes);
check("SWITCH", "2,2,3,4", 3);
check("IFERROR", "1/0,7", 7);
check("IFNA", "NA(),7", 7);
check("CHOOSE", "2,3,4", 4);
check("CHAR UNICHAR", "65", "A");
check("CODE UNICODE", '"A"', 65);
check("COMPLEX", "2,1", "2+i");
check("IMABS", '"3+4i"', 5);
check("IMAGINARY", '"2+i"', 1);
check("IMREAL", '"2+i"', 2);
check("IMARGUMENT", '"i"', pi / 2);
check("IMCONJUGATE", '"2+i"', "2-i");
check("IMCOS IMCOSH IMEXP", "0", "1");
check("IMCOT IMCSC IMSEC IMTAN", "1", (v) => Math.abs(parseFloat(v)) > 0 && Number.isFinite(Number(v)));
check("IMCSCH IMSECH", "1", (v) => Number.isFinite(Number(v)) && Number(v) > 0);
check("IMSIN IMSINH", "0", "0");
check("IMDIV", "4,2", "2");
check("IMPRODUCT IMPOWER", "2,2", "4");
check("IMSUM", "1,2", "3");
check("IMSUB", "3,2", "1");
check("IMLN IMLOG10 IMLOG2", "1", "0");
check("IMSQRT", "4", "2");
check("SUMIF", 'A1:A3,">1"', 5);
check("COUNTIF COUNTIFS", 'A1:A3,">1"', 2);
check("AVERAGEIF", 'A1:A3,">1"', 2.5);
check("SUMIFS", 'B1:B3,A1:A3,">1"', 10);
check("MINIFS", 'B1:B3,A1:A3,">1"', 4);
check("MAXIFS", 'B1:B3,A1:A3,">1"', 6);
check("COUNTBLANK", "A4:A5", 2);
check("COUNTUNIQUE", "1,1,2", 2);
const db = "D1:E4,2,G1:G2";
check("DCOUNT DCOUNTA", db, 2);
check("DPRODUCT", db, 24);
check("DSTDEV", db, Math.sqrt(2));
check("DSTDEVP DVARP", db, 1);
check("DSUM", db, 10);
check("DVAR", db, 2);
check("DAVERAGE", db, 5);
check("DGET", "D1:E4,2,H1:H2", 6);
check("DMAX", db, 6);
check("DMIN", db, 4);
check("DATE", "2036,12,31", 50040);
check("TIME", "12,0,0", 0.5);
check("MONTH", "50040", 12);
check("YEAR", "50040", 2036);
check("DAY", "50040", 31);
check("HOUR", "0.5", 12);
check("MINUTE SECOND", "0.5", 0);
check("TEXT", '50040,"yyyy-mm-dd"', "2036-12-31");
check("EOMONTH", "50039,0", 50040);
check("DAYS", "5,3", 2);
check("WEEKDAY", "44197", 6);
check("WEEKNUM", "44197", 1);
check("ISOWEEKNUM", "44197", 53);
check("DATEVALUE", '"01/01/2021"', 44197);
check("TIMEVALUE", '"12:00"', 0.5);
check("NOW TODAY", "", (n) => Math.abs(n - (Date.now() / 86400000 + 25569)) < 2);
check("EDATE", "44197,1", 44228);
check("DAYS360", "44197,44228", 30);
check("DATEDIF", '44197,44228,"M"', 1);
check("YEARFRAC", "44197,44562", 1);
check("INTERVAL", "1", "PT1S");
check("NETWORKDAYS NETWORKDAYS.INTL", "44197,44200", 2);
check("WORKDAY WORKDAY.INTL", "44197,1", 44200);
check("DEGREES", "PI()", 180);
check("DELTA", "1,1", 1);
check("EXP", "1", e);
check("PMT", "0,2,100", -50);
check("IPMT", "0.1,1,2,100", -10);
check("PPMT", "0,1,2,100", -50);
check("FV", "0,2,-50", 100);
check("CUMIPMT", "0.1,2,100,1,1,0", -10);
check("CUMPRINC", "0.1,1,100,1,1,0", -100);
check("DB", "100,25,2,1", 50);
check("DDB", "100,0,2,1", 100);
check("DOLLARDE", "1.5,8", 1.625);
check("DOLLARFR", "1.625,8", 1.5);
check("EFFECT NOMINAL", "0.1,1", 0.1);
check("ISPMT", "0.1,1,2,100", -5);
check("NPER", "0,-50,100", 2);
check("PV", "0,2,-50", 100);
check("RATE", "1,0,-100,110", 0.1);
check("RRI", "1,100,110", 0.1);
check("SLN", "100,0,2", 50);
check("SYD", "90,0,2,1", 60);
check("TBILLEQ TBILLPRICE TBILLYIELD", "44197,44228,0.1", (x) => Number.isFinite(x) && x > 0);
check("FVSCHEDULE", "10,A1:A2", 60);
check("NPV", "0,1,2", 3);
check("MIRR", "J1:J2,0.1,0.1", 0.1);
check("PDURATION", "0.1,100,110", 1);
check("XNPV", "0.1,J1:J2,K1:K2", 0);
check("IRR", "J1:J2", 0.1);
check("XIRR", "J1:J2,K1:K2", 0.1);
check("FORMULATEXT", "L1", "=1+1");
check("HYPERLINK", '"https://example.org","site"', "site");
check("COLUMN ROW", "A1", 1);
check("COLUMNS ROWS", "A1:B2", 2);
check("ISBINARY", "101", yes);
check("ISERR ISERROR", "1/0", yes);
check("ISFORMULA", "L1", yes);
check("ISNA", "NA()", yes);
check("ISREF ISNUMBER ISNONTEXT ISODD", "A1", yes);
check("ISBLANK", "A5", yes);
check("ISLOGICAL", "TRUE", yes);
check("ISTEXT", '"x"', yes);
check("INDEX", "A1:A3,2", 2);
check("NA", "", "#N/A");
check("SHEET SHEETS", "", 1);
check("ISEVEN", "2", yes);
check("LOG10 LOG", "100", 2);
check("LN", "1", 0);
check("VLOOKUP", "2,A1:B3,2,FALSE", 4);
check("HLOOKUP", "2,A1:B3,2,FALSE", 4);
check("XLOOKUP", "2,A1:A3,B1:B3", 4);
check("MATCH XMATCH", "2,A1:A3,0", 2);
check("PI", "", pi);
check("SQRTPI", "1", Math.sqrt(pi));
check("FACT", "4", 24);
check("FACTDOUBLE", "4", 8);
check("COMBIN", "4,2", 6);
check("COMBINA", "3,2", 6);
check("GCD", "4,6", 2);
check("LCM", "4,6", 12);
check("MROUND", "5,2", 6);
check("MULTINOMIAL", "2,2", 6);
check("QUOTIENT", "5,2", 2);
check("SERIESSUM", "1,1,1,A1:A3", 6);
check("SIGN", "-1", -1);
check("SUMX2MY2", "A1:A3,B1:B3", -42);
check("SUMX2PY2", "A1:A3,B1:B3", 70);
check("SUMXMY2", "A1:A3,B1:B3", 14);
check("MMULT", "A1:A1,B1:B1", 2);
check("MAXPOOL", "A1:B2,2", 4);
check("MEDIANPOOL", "A1:B2,2", 2);
check("MEDIAN", "A1:A3", 2);
check("LARGE SMALL", "A1:A3,2", 2);
check("MOD", "5,2", 1);
check("SUM", "A1:A3", 6);
check("SUMSQ", "A1:A3", 14);
check("MAX MAXA COUNT COUNTA", "A1:A3", 3);
check("MIN MINA", "A1:A3", 1);
check("AVERAGE AVERAGEA", "A1:A3", 2);
check("PRODUCT", "A1:A3", 6);
check("VAR.S VARA STDEV.S STDEVA VAR STDEV VARS STDEVS", "A1:A3", 1);
check("VAR.P VARPA VARP", "A1:A3", 2 / 3);
check("STDEV.P STDEVPA STDEVP", "A1:A3", Math.sqrt(2 / 3));
check("SUBTOTAL", "9,A1:A3", 6);
check("PERCENTILE.INC PERCENTILE.EXC PERCENTILE", "A1:A3,0.5", 2);
check("QUARTILE.INC QUARTILE.EXC QUARTILE", "A1:A3,2", 2);
check("POWER", "2,3", 8);
check("RADIANS", "180", pi);
check("DEC2BIN OCT2BIN HEX2BIN", "2", "10");
check("DEC2OCT DEC2HEX OCT2HEX HEX2OCT", "2", "2");
check("BIN2OCT BIN2HEX", "10", "2");
check("BIN2DEC", "10", 2);
check("HEX2DEC OCT2DEC", "2", 2);
check("DECIMAL", '"10",2', 2);
check("BASE", "2,2", "10");
check("RAND", "", (x) => x >= 0 && x < 1);
check("RANDBETWEEN", "1,2", (x) => x === 1 || x === 2);
check("ROMAN", "4", "IV");
check("ARABIC", '"IV"', 4);
check("ROUNDUP EVEN CEILING.MATH CEILING.PRECISE ISO.CEILING", "1.2", 2);
check("ROUNDDOWN ROUND INT FLOOR.MATH FLOOR.PRECISE TRUNC", "1.2", 1);
check("ODD", "1.2", 3);
check("CEILING", "1.2,1", 2);
check("FLOOR", "1.2,1", 1);
check("SEQUENCE", "1", 1);
for (const [op, out] of Object.entries({
  ADD: 5,
  CONCAT: "23",
  DIVIDE: 2 / 3,
  EQ: false,
  GT: false,
  GTE: false,
  LT: true,
  LTE: true,
  MINUS: -1,
  MULTIPLY: 6,
  NE: true,
  POW: 8,
}))
  check("HF." + op, "2,3", out);
check("HF.UMINUS", "2", -2);
check("HF.UPLUS", "2", 2);
check("HF.UNARY_PERCENT", "2", 0.02);
check("SQRT", "4", 2);
check("AVEDEV", "A1:A3", 2 / 3);
check("DEVSQ", "A1:A3", 2);
check("GEOMEAN HARMEAN", "2,2", 2);
const pair = "A1:A3,B1:B3";
check("CORREL RSQ PEARSON", pair, 1);
check("COVARIANCE.P COVAR COVARIANCEP", pair, 4 / 3);
check("COVARIANCE.S COVARIANCES", "B1:B3,A1:A3", 2);
check("SLOPE", pair, 0.5);
check("STEYX", pair, 0);
check("Z.TEST ZTEST", "A1:A3,2", 0.5);
check("F.TEST FTEST CHISQ.TEST CHITEST", "A1:A3,A1:A3", 1);
check("T.TEST TTEST", "A1:A3,A1:A3,2,2", 1);
check("SKEW SKEW.P SKEWP", "A1:A3", 0);
check("ERF FISHER FISHERINV GAUSS", "0", 0);
check("GAMMALN GAMMALN.PRECISE", "1", 0);
check("GAMMA", "1", 1);
check("ERFC", "0", 1);
check("EXPON.DIST EXPONDIST", "0,1,TRUE", 0);
check("GAMMA.DIST GAMMADIST", "1,1,1,TRUE", 1 - 1 / e);
check("GAMMA.INV GAMMAINV", "0.5,1,1", Math.LN2);
check("BETA.DIST", "0.5,1,1,TRUE", 0.5);
check("BETA.INV BETAINV BETADIST", "0.5,1,1", 0.5);
check("BINOM.DIST BINOMDIST", "0,1,0.5,FALSE", 0.5);
check("BINOM.INV CRITBINOM", "1,0.5,0.8", 1);
check("BESSELI BESSELJ", "0,0", 1);
check("BESSELK", "1,0", 0.421024438);
check("BESSELY", "1,0", 0.088256964);
check("CHISQ.DIST", "1,2,TRUE", 1 - Math.exp(-0.5));
check("CHISQ.DIST.RT CHIDIST CHIDISTRT", "1,2", Math.exp(-0.5));
check("CHISQ.INV CHISQ.INV.RT CHIINV CHIINVRT", "0.5,2", 2 * Math.LN2);
check("F.DIST", "1,2,2,TRUE", 0.5);
check("F.DIST.RT FDIST FDISTRT", "1,2,2", 0.5);
check("F.INV F.INV.RT FINV FINVRT", "0.5,2,2", 1);
check("WEIBULL.DIST WEIBULL WEIBULLDIST", "1,1,1,TRUE", 1 - 1 / e);
check("POISSON.DIST POISSON POISSONDIST", "0,1,FALSE", 1 / e);
check("HYPGEOM.DIST", "1,1,1,2,FALSE", 0.5);
check("HYPGEOMDIST", "1,1,1,2", 0.5);
check("T.DIST", "0,4,TRUE", 0.5);
check("T.DIST.2T TDIST2T", "0,4", 1);
check("T.DIST.RT TDISTRT", "0,4", 0.5);
check("TDIST", "0,4,1", 0.5);
check("T.INV", "0.5,4", 0);
check("T.INV.2T TINV TINV2T", "0.5,1", 1);
check("LOGNORM.DIST", "1,0,1,TRUE", 0.5);
check("LOGNORM.INV LOGINV LOGNORMINV", "0.5,0,1", 1);
check("LOGNORMDIST", "1,0,1", 0.5);
check("NORM.DIST NORMDIST", "0,0,1,TRUE", 0.5);
check("NORM.INV NORMINV", "0.5,0,1", 0);
check("NORM.S.DIST", "0,TRUE", 0.5);
check("NORMSDIST", "0", 0.5);
check("NORM.S.INV NORMSINV", "0.5", 0);
check("PHI", "0", 1 / Math.sqrt(2 * pi));
check("NEGBINOM.DIST", "0,1,0.5,FALSE", 0.5);
check("NEGBINOMDIST", "0,1,0.5", 0.5);
check("CONFIDENCE.NORM CONFIDENCE", "0.05,1,100", 0.195996398);
check("CONFIDENCE.T", "0.05,1,100", 0.1984217);
check("STANDARDIZE", "2,1,1", 1);
check("SUMPRODUCT", pair, 28);
check("CONCAT CONCATENATE", '"a","b"', "ab");
check("EXACT", '"a","A"', false);
check("SPLIT", '"a b",0', "a");
check("LEN", '"ab"', 2);
check("LOWER", '"AB"', "ab");
check("MID", '"abc",2,1', "b");
check("TRIM", '" a "', "a");
check("T CLEAN", '"a"', "a");
check("N", "TRUE", 1);
check("PROPER", '"abc"', "Abc");
check("REPT", '"a",2', "aa");
check("RIGHT", '"ab",1', "b");
check("LEFT", '"ab",1', "a");
check("REPLACE", '"ab",1,1,"c"', "cb");
check("SEARCH FIND", '"b","ab"', 2);
check("SUBSTITUTE", '"ab","a","c"', "cb");
check("UPPER", '"a"', "A");
check("VALUE", '"12"', 12);
check("TEXTJOIN", '"-",TRUE,A1:A3', "1-2-3");
check("ACOS ACOSH", "1", 0);
check("ASIN SIN TAN ATAN SINH TANH ASINH ATANH", "0", 0);
check("COS SEC COSH SECH", "0", 1);
check("ATAN2", "1,0", 0);
check("ACOT", "1", pi / 4);
check("COT", "PI()/4", 1);
check("CSC", "PI()/2", 1);
check("COTH", "1", 1 / Math.tanh(1));
check("CSCH", "1", 1 / Math.sinh(1));
check("ACOTH", "2", Math.atanh(0.5));
check("VERSION", "", "HyperFormula v3.5.0");

test("function picker documents every supported function and alias in both languages", async () => {
  const { functionCatalog } = await loadSource("src/formula/catalog.ts");
  for (const language of ["zh", "en"]) {
    const catalog = functionCatalog(language);
    assert.deepEqual(catalog.map(entry => entry.name), [...cases.keys()].sort());
    assert.equal(new Set(catalog.map(entry => entry.category)).size, 14);
    for (const entry of catalog) {
      assert.ok(entry.description, entry.name);
      assert.ok(entry.signature.startsWith(`${entry.name}(`));
    }
  }
});

test("every registered 3.5.0 function and Excel compatibility function computes through the workbook adapter", () => {
  const b = book(),
    s = b.sheets[0],
    engine = new FormulaSession(b);
  [
    [1, 2, null, "key", "amount", null, "key", "key", null, -100, 44197, null, 1, 2],
    [2, 4, null, 1, 2, null, ">1", 3, null, 110, 44562, null, 1, 2],
    [3, 6, null, 2, 4],
    [null, null, null, 3, 6],
  ].forEach((line, r) =>
    line.forEach((value, c) => {
      if (value !== null) s.cells[`${r},${c}`] = { value };
    }),
  );
  s.cells["0,11"] = { formula: "=1+1" };
  const suite = [...nativeFunctions, "CONCAT", "XMATCH"];
  assert.deepEqual(new Set(suite), new Set(cases.keys()));
  assert.equal(nativeFunctions.filter((n) => n !== "OFFSET").length, 422);
  const errors = [];
  suite.forEach((n, i) => {
    if (!cases.has(n)) errors.push(`missing ${n}`);
    else s.cells[`${i},20`] = { formula: cases.get(n)[0] };
  });
  try {
    engine.rebuild();
    suite.forEach((n, i) => {
      if (!cases.has(n)) return;
      const [formula, expected] = cases.get(n),
        value = s.cells[`${i},20`].value;
      const ok =
        typeof expected === "function"
          ? expected(value)
          : typeof expected === "number"
            ? typeof value === "number" && Math.abs(value - expected) < 1e-6
            : expected === value;
      if (!ok) errors.push(`${formula} got ${JSON.stringify(value)} expected ${expected}`);
    });
    assert.deepEqual(errors, []);
  } finally {
    engine.destroy();
  }
});

test("year boundaries and both date systems are stable in formulas, TEXT and formatted cells", () => {
  for (const date1904 of [false, true]) {
    const b = book();
    b.date1904 = date1904;
    const cells = b.sheets[0].cells,
      engine = new FormulaSession(b),
      dates = [];
    if (!date1904) dates.push([59, "1900-02-28"], [60, "1900-02-29"], [61, "1900-03-01"]);
    for (let year = 1905; year <= 2200; year++)
      for (const day of [30, 31, 32]) {
        const ms = Date.UTC(year, 11, day);
        dates.push([ms / 86400000 + (date1904 ? 24107 : 25569), new Date(ms).toISOString().slice(0, 10)]);
      }
    dates.forEach(([n], i) => {
      cells[`${i},0`] = { value: n };
      for (const [j, fn] of ["YEAR", "MONTH", "DAY", "TEXT"].entries())
        cells[`${i},${j + 1}`] = { formula: `=${fn}(A${i + 1}${j === 3 ? ',"yyyy-mm-dd"' : ""})` };
      cells[`${i},5`] = { formula: `=A${i + 1}`, style: { numberFormat: "date" } };
    });
    try {
      engine.rebuild();
      dates.forEach(([n, iso], i) => {
        assert.deepEqual(
          [1, 2, 3, 4].map((j) => cells[`${i},${j}`].value),
          [...iso.split("-").map(Number), iso],
          String(n),
        );
        assert.equal(cells[`${i},5`].formatted, iso);
      });
    } finally {
      engine.destroy();
    }
  }
});
test("normalization, XMATCH modes, ranges and sparse large workbook deltas", () => {
  const b = book(),
    s = b.sheets[0],
    engine = new FormulaSession(b),
    c = s.cells;
  assert.equal(
    normalize(`=_xlfn._xlws.XLOOKUP("_xlfn.IFS",'TRUE'!A1:A3,B1:B3)`),
    `=XLOOKUP("_xlfn.IFS",'TRUE'!A1:A3,B1:B3)`,
  );
  [1, 3, 5, 5].forEach((value, i) => {
    c[`${i},0`] = { value };
    c[`${i},1`] = { value: 6 - value };
  });
  c["0,2"] = { value: "ABC" };
  c["50000,0"] = { value: 8 };
  const formulas = [
    "_xlfn.XMATCH(5,A1:A4,0,-1)",
    "XMATCH(4,A1:A4,-1)",
    "XMATCH(4,A1:A4,1)",
    "XMATCH(3,A1:A4,0,2)",
    "XMATCH(3,B1:B4,0,-2)",
    'XMATCH("a*",C1:C1,2)',
    '_xlfn.CONCAT(A1:A2,"!")',
    "_xlfn.IFS(TRUE,5)",
    '_xlfn.MAXIFS(A1:A4,A1:A4,">0")',
    '_xlfn.MINIFS(A1:A4,A1:A4,">0")',
    "INDEX(B1:B3,MATCH(3,A1:A3,0))",
    "A50001+1",
    "IFERROR(1/0,7)",
    "_xlfn._xlws.XLOOKUP(3,A1:A4,B1:B4)",
  ];
  formulas.forEach((f, i) => (c[`${i},4`] = { formula: "=" + f }));
  try {
    engine.rebuild();
    assert.deepEqual(
      formulas.map((_, i) => c[`${i},4`].value),
      [4, 2, 3, 2, 2, 1, "13!", 5, 5, 1, 3, 9, 7, 3],
    );
    const h = engine.hf;
    c["50000,0"].value = 11;
    engine.sync(s, ["50000,0"]);
    assert.equal(c["11,4"].value, 12);
    assert.equal(engine.hf, h);
  } finally {
    engine.destroy();
  }
  assert.equal(lifecycle.created, lifecycle.destroyed);
});
