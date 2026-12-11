/**
 * How each of Excel's worksheet functions reads, in one table: the one place
 * the engine learns what a formula's value hangs on. A function is named as
 * a formula calls it (upper-cased, without the _xlfn. or _xlws. prefix a file
 * stores newer ones with). Its reading is one or more of these kinds:
 *
 * - values: the values of the cells its arguments name (every function here)
 * - stretched: a range it reads further than written, to the shape of another
 *   argument (SUMIF(A1:A3,">0",B1) sums B1:B3; LOOKUP's result vector)
 * - kind: whether a cell it names holds a formula, or the formula's text
 *   (ISFORMULA, FORMULATEXT), which change with no value changing
 * - position: where a cell, a range or the formula itself sits, or the shape
 *   of what it reads: its value changes when a line is inserted or deleted
 *   inside or before what it reads, even an empty line (ROW, ROWS, MATCH,
 *   INDEX, COUNTBLANK, …); and SINGLE, Excel's @, which reads the one cell of
 *   a range in the formula's own row or column (reads.ts gives it to a range
 *   written where one value is expected: a formula saved before dynamic
 *   arrays reads it so)
 * - visibility: which rows show (SUBTOTAL, AGGREGATE)
 *
 * A function not in the table reads what cannot be told (`readsOf` is
 * undefined): INDIRECT and OFFSET build a reference at run time, CELL may
 * read the cell last changed, LAMBDA and LET name what they read as they go,
 * and the rest read a pivot table, a data table, another program or the web.
 * Nothing is plain by default: a function Excel adds is cannot-tell until it
 * is entered here.
 */

/** Every function whose reading can be told: each reads the values its arguments name. */
const LIST = `
ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDRESS AGGREGATE AMORDEGRC AMORLINC AND ARABIC AREAS
ARRAYTOTEXT ASC ASIN ASINH ATAN ATAN2 ATANH AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BAHTTEXT
BASE BESSELI BESSELJ BESSELK BESSELY BETADIST BETA.DIST BETAINV BETA.INV BIN2DEC BIN2HEX BIN2OCT
BINOMDIST BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW
CEILING CEILING.MATH CEILING.PRECISE CHAR CHIDIST CHIINV CHITEST CHISQ.DIST CHISQ.DIST.RT
CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSE CHOOSECOLS CHOOSEROWS CLEAN CODE COLUMN COLUMNS COMBIN
COMBINA COMPLEX CONCAT CONCATENATE CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CORREL COS COSH
COT COTH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM
COUPPCD COVAR COVARIANCE.P COVARIANCE.S CRITBINOM CSC CSCH CUMIPMT CUMPRINC DATE DATEDIF DATEVALUE
DAVERAGE DAY DAYS DAYS360 DB DBCS DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX DEC2OCT DECIMAL DEGREES DELTA
DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR DPRODUCT DROP DSTDEV DSTDEVP DSUM DURATION DVAR
DVARP EDATE EFFECT ENCODEURL EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EVEN EXACT EXP
EXPAND EXPON.DIST EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FACT FACTDOUBLE FALSE FDIST
FILTER FIND FINDB FINV FISHER FISHERINV FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FORECAST
FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR
FORMULATEXT FREQUENCY FTEST FV FVSCHEDULE GAMMA GAMMA.DIST GAMMA.INV GAMMADIST GAMMAINV GAMMALN
GAMMALN.PRECISE GAUSS GCD GEOMEAN GESTEP GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR
HSTACK HYPERLINK HYPGEOM.DIST HYPGEOMDIST IF IFERROR IFNA IFS IMABS IMAGINARY IMARGUMENT
IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT
IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM IMTAN INDEX INT INTERCEPT INTRATE IPMT IRR
ISBLANK ISERR ISERROR ISEVEN ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD
ISOMITTED ISOWEEKNUM ISPMT ISREF ISTEXT JIS KURT LARGE LCM LEFT LEFTB LEN LENB LINEST LN LOG LOG10
LOGEST LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOOKUP LOWER MAKEARRAY MAP MATCH MAX MAXA MAXIFS
MDETERM MDURATION MEDIAN MID MIDB MIN MINA MINIFS MINUTE MINVERSE MIRR MMULT MOD MODE MODE.MULT
MODE.SNGL MONTH MROUND MULTINOMIAL MUNIT N NA NEGBINOM.DIST NEGBINOMDIST NETWORKDAYS
NETWORKDAYS.INTL NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST
NORMSINV NOT NOW NPER NPV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE ODDFYIELD ODDLPRICE
ODDLYIELD OR PDURATION PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC PERCENTRANK
PERCENTRANK.EXC PERCENTRANK.INC PERMUT PERMUTATIONA PHI PHONETIC PI PMT POISSON POISSON.DIST POWER
PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT PROPER PV QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT
RADIANS RAND RANDARRAY RANDBETWEEN RANK RANK.AVG RANK.EQ RATE RECEIVED REDUCE REPLACE REPLACEB
REPT RIGHT RIGHTB ROMAN ROUND ROUNDDOWN ROUNDUP ROW ROWS RRI RSQ SCAN SEARCH SEARCHB SEC SECH
SECOND SEQUENCE SERIESSUM SHEET SHEETS SIGN SIN SINGLE SINH SKEW SKEW.P SLN SLOPE SMALL SORT SORTBY
SQRT SQRTPI STANDARDIZE STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STEYX SUBSTITUTE SUBTOTAL SUM
SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 SWITCH SYD T T.DIST T.DIST.2T T.DIST.RT
T.INV T.INV.2T T.TEST TAKE TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXT TEXTAFTER TEXTBEFORE
TEXTJOIN TEXTSPLIT TIME TIMEVALUE TINV TOCOL TOROW TODAY TRANSPOSE TREND TRIM TRIMMEAN TRUE TRUNC
TTEST TYPE UNICHAR UNICODE UNIQUE UPPER VALUE VALUETOTEXT VAR VAR.P VAR.S VARA VARP VARPA VDB
VLOOKUP VSTACK WEEKDAY WEEKNUM WEIBULL WEIBULL.DIST WORKDAY WORKDAY.INTL WRAPCOLS WRAPROWS XIRR
XLOOKUP XMATCH XNPV XOR YEAR YEARFRAC YIELD YIELDDISC YIELDMAT Z.TEST ZTEST
`;

/** The kinds of reading a function has beyond the values its arguments name. */
const BEYOND_VALUES: Record<Exclude<ReadingKind, 'values'>, string> = {
  stretched: 'SUMIF AVERAGEIF LOOKUP',
  // SUBTOTAL and AGGREGATE skip the cells of their ranges holding a subtotal (nested-subtotals.ts)
  kind: 'ISFORMULA FORMULATEXT SUBTOTAL AGGREGATE',
  position: `
    ROW COLUMN ROWS COLUMNS AREAS SHEET SHEETS MATCH XMATCH INDEX VLOOKUP HLOOKUP LOOKUP XLOOKUP
    COUNTBLANK COUNTIF COUNTIFS MINIFS MAXIFS TEXTJOIN ARRAYTOTEXT TRANSPOSE TAKE DROP CHOOSEROWS
    CHOOSECOLS WRAPROWS WRAPCOLS TOCOL TOROW EXPAND HSTACK VSTACK SORT SORTBY UNIQUE FILTER MMULT
    MINVERSE MDETERM FREQUENCY LINEST LOGEST TREND GROWTH XNPV XIRR DAVERAGE DCOUNT DCOUNTA DGET
    DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR DVARP
    SINGLE`,
  visibility: 'SUBTOTAL AGGREGATE',
};

/** How a function reads. */
export type ReadingKind = 'values' | 'stretched' | 'kind' | 'position' | 'visibility';

const words = (text: string): string[] => text.split(/\s+/).filter(Boolean);

const TABLE: ReadonlyMap<string, ReadonlySet<ReadingKind>> = (() => {
  const table = new Map<string, Set<ReadingKind>>();
  for (const name of words(LIST)) table.set(name, new Set(['values']));
  for (const [kind, names] of Object.entries(BEYOND_VALUES))
    for (const name of words(names)) {
      const kinds = table.get(name);
      if (!kinds)
        throw new Error(`${name} has a reading beyond its values but is not in the table`);
      kinds.add(kind as ReadingKind);
    }
  return table;
})();

/** How a function reads, by the name a formula calls it; undefined when that cannot be told. */
export function readsOf(name: string): ReadonlySet<ReadingKind> | undefined {
  return TABLE.get(name.toUpperCase());
}

/**
 * The functions given a range whose result does not move when the range's
 * lines are put in another order or an empty line is inserted in it:
 * `SUM(A1:A9)` reads the values, `NPV(0.1,A1:A9)` and `SERIESSUM(2,0,1,A1:A9)`
 * read them in order. A range given straight to any other function reads by
 * position (reads.ts): the formula is fed when a line moves inside it. The
 * list is what a generated test shows (tests/engine/order-free.test.ts): it
 * gives every function of the table not already reading by position, under
 * sixteen argument shapes, sixteen sets of numbers with their lines permuted
 * and an empty one inserted, to HyperFormula, and the functions whose result
 * never moved, of those it computes, are this list. A function the test
 * cannot compute (HyperFormula does not have it, or no shape fits) is not
 * shown, so it reads by position. AND is not here though Excel's skips an
 * empty cell: HyperFormula reads one as 0, so the test cannot show it.
 */
export const ORDER_FREE_FUNCTIONS: ReadonlySet<string> = new Set(
  words(`
    AVEDEV AVERAGE AVERAGEA AVERAGEIF CORREL COUNT COUNTA COVAR COVARIANCE.P COVARIANCE.S DEVSQ
    F.TEST FTEST FVSCHEDULE GCD GEOMEAN HARMEAN IMPRODUCT IMSUM ISFORMULA LARGE LCM MAX MAXA MEDIAN
    MIN MINA MULTINOMIAL NETWORKDAYS.INTL OR PEARSON PERCENTILE PERCENTILE.EXC PERCENTILE.INC
    PRODUCT QUARTILE QUARTILE.EXC QUARTILE.INC RSQ SKEW SKEW.P SLOPE SMALL STDEV STDEV.P STDEV.S
    STDEVA STDEVP STDEVPA STEYX SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2
    SUMXMY2 T.TEST TTEST VAR VAR.P VAR.S VARA VARP VARPA WORKDAY.INTL XOR Z.TEST ZTEST`),
);

/** Every function whose reading can be told. */
export const TOLD_FUNCTIONS: ReadonlySet<string> = new Set(TABLE.keys());

/** Functions whose value changes without any cell changing: a stored value is of another moment. */
export const VOLATILE_FUNCTIONS: ReadonlySet<string> = new Set([
  'NOW',
  'TODAY',
  'RAND',
  'RANDBETWEEN',
  'RANDARRAY',
  'OFFSET',
  'INDIRECT',
  'CELL',
  'INFO',
]);

/**
 * Functions Excel has whose reading cannot be told: known, so a formula
 * calling one is written, and marked where a change reaches it.
 */
const CANNOT_TELL = `
INDIRECT OFFSET CELL INFO LET LAMBDA GETPIVOTDATA CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY
CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE WEBSERVICE FILTERXML RTD CALL REGISTER.ID
EUROCONVERT SQL.REQUEST STOCKHISTORY IMAGE GROUPBY PIVOTBY PERCENTOF TRIMRANGE REGEXTEST
REGEXEXTRACT REGEXREPLACE ECMA.CEILING ANCHORARRAY
`;

/**
 * How a file stores a function newer than Excel 2007: `_xlfn.` before its
 * name, and `_xlfn._xlws.` for FILTER and SORT. Excel reads one stored
 * without its prefix as a name it does not know: #NAME?. The rest are
 * stored as they are written.
 */
const STORED_WITH_XLFN = `
AGGREGATE BETA.DIST BETA.INV BINOM.DIST BINOM.INV CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT
CHISQ.INV CHISQ.INV.RT CHISQ.TEST CONFIDENCE.NORM CONFIDENCE.T COVARIANCE.P COVARIANCE.S
ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FLOOR.PRECISE
GAMMA.DIST GAMMA.INV GAMMALN.PRECISE HYPGEOM.DIST ISO.CEILING LOGNORM.DIST LOGNORM.INV MODE.MULT
MODE.SNGL NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV
PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC POISSON.DIST QUARTILE.EXC
QUARTILE.INC RANK.AVG RANK.EQ STDEV.P STDEV.S T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST
VAR.P VAR.S WEIBULL.DIST WORKDAY.INTL Z.TEST ECMA.CEILING
ACOT ACOTH ARABIC BASE BINOM.DIST.RANGE BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING.MATH
COMBINA COT COTH CSC CSCH DAYS DECIMAL ENCODEURL FILTERXML FLOOR.MATH FORMULATEXT GAMMA GAUSS IFNA
IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM MUNIT NUMBERVALUE
PDURATION PERMUTATIONA PHI RRI SEC SECH SHEET SHEETS SKEW.P UNICHAR UNICODE WEBSERVICE XOR
FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR
CONCAT IFS MAXIFS MINIFS SWITCH TEXTJOIN
XLOOKUP XMATCH SORTBY UNIQUE SEQUENCE RANDARRAY SINGLE ANCHORARRAY LET LAMBDA MAKEARRAY MAP
REDUCE SCAN BYROW BYCOL ISOMITTED TEXTBEFORE TEXTAFTER TEXTSPLIT VSTACK HSTACK TOCOL TOROW
WRAPROWS WRAPCOLS TAKE DROP CHOOSEROWS CHOOSECOLS EXPAND ARRAYTOTEXT VALUETOTEXT STOCKHISTORY
IMAGE GROUPBY PIVOTBY PERCENTOF TRIMRANGE REGEXTEST REGEXEXTRACT REGEXREPLACE
`;
const STORED_WITH_XLWS = 'FILTER SORT';

/**
 * Functions a typed formula may not call, because Excel stores a formula with
 * them in more than a prefix, which the engine does not write: LET and
 * LAMBDA (and what takes a LAMBDA) store each name they define with
 * `_xlpm.`; the dynamic-array functions return several values, stored with
 * the cell's dynamic-array data (and the cells they fill); SINGLE and
 * ANCHORARRAY are what Excel writes for @ and #. Each with the reason given
 * in a refusal.
 */
const TYPED_NOT_STORED: Record<string, string> = {
  ...Object.fromEntries(
    words('LET LAMBDA MAP REDUCE SCAN MAKEARRAY BYROW BYCOL ISOMITTED').map((name) => [
      name,
      'Excel stores the names a LET or a LAMBDA defines in a form of its own, which the engine does not write',
    ]),
  ),
  ...Object.fromEntries(
    words(
      `FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY TEXTSPLIT VSTACK HSTACK TOCOL TOROW WRAPROWS
      WRAPCOLS TAKE DROP CHOOSEROWS CHOOSECOLS EXPAND GROUPBY PIVOTBY TRIMRANGE`,
    ).map((name) => [
      name,
      'it returns several values, which Excel stores with dynamic-array data the engine does not write',
    ]),
  ),
  SINGLE: 'Excel stores @ in a form of its own, which the engine does not write',
  ANCHORARRAY: 'Excel stores # in a form of its own, which the engine does not write',
};

/** Every function Excel has, as a formula calls it. */
export const KNOWN_FUNCTIONS: ReadonlySet<string> = new Set([
  ...TABLE.keys(),
  ...words(CANNOT_TELL),
]);

/** The prefix a file stores a function with ('' for none), by the name a formula calls it. */
export function storedPrefix(name: string): string {
  const upper = name.toUpperCase();
  if (XLWS.has(upper)) return '_xlfn._xlws.';
  return XLFN.has(upper) ? '_xlfn.' : '';
}

const XLFN: ReadonlySet<string> = new Set(words(STORED_WITH_XLFN));
const XLWS: ReadonlySet<string> = new Set(words(STORED_WITH_XLWS));

/** Every function a file stores with a prefix. */
export const PREFIXED_FUNCTIONS: ReadonlySet<string> = new Set([...XLFN, ...XLWS]);

/** Why a typed formula may not call `name`, or undefined when it may. */
export function notStoredWhenTyped(name: string): string | undefined {
  return TYPED_NOT_STORED[name.toUpperCase()];
}
