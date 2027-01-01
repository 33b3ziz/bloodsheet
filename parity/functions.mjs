// The functions to try, by family, and what each argument should mostly be:
//   n number, i small whole number, p number from 0 to 1, + number above 0, t text, l truth value,
//   v any single value, d date, r range of numbers, R range of anything, w range of words,
//   q range of numbers above 0, c condition, a block of values, f LAMBDA, T number format,
//   h base-16 text, z complex number, u unit, D/F/C database, field and criteria
// A `?` after it means the argument may be left out, a `*` that there may be more of them.
export const FAMILIES = {
  logic: {
    IF: 'lvv?', IFERROR: 'vv', IFNA: 'vv', IFS: 'lvlv', SWITCH: 'vvvv?v?', AND: 'l*', OR: 'l*', XOR: 'l*', NOT: 'l', TRUE: '', FALSE: '',
    ISBLANK: 'v', ISNUMBER: 'v', ISTEXT: 'v', ISLOGICAL: 'v', ISERROR: 'v', ISERR: 'v', ISNA: 'v', ISEVEN: 'n', ISODD: 'n', NA: '', N: 'v',
  },
  totals: { SUM: 'r*', PRODUCT: 'r*', AVERAGE: 'r*', MIN: 'r*', MAX: 'r*', COUNT: 'R*', COUNTA: 'R*', SUMSQ: 'r*' },
  math: {
    ABS: 'n', SIGN: 'n', ROUND: 'ni', ROUNDUP: 'ni', ROUNDDOWN: 'ni', MROUND: 'nn', QUOTIENT: 'nn', SERIESSUM: 'niir', CEILING: 'nn', FLOOR: 'nn', INT: 'n',
    TRUNC: 'ni?', MOD: 'nn', POWER: 'nn', SQRT: '+', EXP: 'i', LN: '+', LOG: '++?', LOG10: '+', PI: '', TANH: 'n', SIN: 'n', COS: 'n', TAN: 'n', SINH: 'i', COSH: 'i',
    ASIN: 'p', ACOS: 'p', ATAN: 'n', ATAN2: 'nn', DEGREES: 'n', RADIANS: 'n', RANDBETWEEN: 'ii', RAND: '', GCD: 'i*', LCM: 'i*', EVEN: 'n', ODD: 'n', FACT: 'i', COMBIN: 'ii',
    CONVERT: 'nuu', SUMPRODUCT: 'rr?', MMULT: 'aa',
  },
  math_extra: {
    ACOSH: '+', ASINH: 'n', ATANH: 'p', ACOT: 'n', ACOTH: '+', COT: 'n', COTH: 'n', CSC: 'n', CSCH: 'n', SEC: 'n', SECH: 'n', ARABIC: 't', ROMAN: 'ii?', BASE: 'iii?', DECIMAL: 'hi',
    'CEILING.MATH': 'nn?i?', 'CEILING.PRECISE': 'nn?', 'FLOOR.MATH': 'nn?i?', 'FLOOR.PRECISE': 'nn?', 'ISO.CEILING': 'nn?', COMBINA: 'ii', FACTDOUBLE: 'i', MULTINOMIAL: 'i*', SQRTPI: '+',
    SUMX2MY2: 'rr', SUMX2PY2: 'rr', SUMXMY2: 'rr', MDETERM: 'a', PERCENTOF: 'rr', DAYS360: 'ddl?', MINVERSE: 'a', MUNIT: 'i',
  },
  dates: {
    DATE: 'iii', YEAR: 'd', MONTH: 'd', DAY: 'd', WEEKDAY: 'di?', WEEKNUM: 'di?', ISOWEEKNUM: 'd', EDATE: 'di', EOMONTH: 'di', TODAY: '', HOUR: 'n', MINUTE: 'n', SECOND: 'n', TIME: 'iii',
    DATEDIF: 'ddy', DATEVALUE: 't', DAYS: 'dd', TIMEVALUE: 't', YEARFRAC: 'ddi?', 'WORKDAY.INTL': 'dii?', NETWORKDAYS: 'dd', 'NETWORKDAYS.INTL': 'ddi?', WORKDAY: 'di',
  },
  blocks: {
    FILTER: 'ac?', SORT: 'ai?i?', SORTBY: 'rr', UNIQUE: 'Rl?l?', SEQUENCE: 'ii?n?n?', CHOOSEROWS: 'aii?', CHOOSECOLS: 'aii?', HSTACK: 'aa', VSTACK: 'aa', TOCOL: 'ai?l?', TOROW: 'ai?l?',
    EXPAND: 'aiiv?', TAKE: 'aii?', DROP: 'aii?', TRANSPOSE: 'a', ROWS: 'a', COLUMNS: 'a', ROW: 'R?', COLUMN: 'R?', INDEX: 'aii?', WRAPROWS: 'riv?', WRAPCOLS: 'riv?', TRIMRANGE: 'Ri?i?',
    OFFSET: 'Riii?i?',
  },
  lookups: {
    VLOOKUP: 'vaik?', HLOOKUP: 'vaik?', MATCH: 'vRi?', XMATCH: 'vRi?i?', XLOOKUP: 'vRRv?i?i?', LOOKUP: 'vRR?', CHOOSE: 'ivvv?', ADDRESS: 'iii?l?t?', AREAS: 'R', HYPERLINK: 'tv?', FORMULATEXT: 'v',
    INDIRECT: 't', INDEX: 'Ri',
  },
  stats: {
    CORREL: 'rr', RSQ: 'rr', PEARSON: 'rr', 'COVARIANCE.P': 'rr', 'COVARIANCE.S': 'rr', COVAR: 'rr', SLOPE: 'rr', INTERCEPT: 'rr', PERCENTILE: 'rp', QUARTILE: 'ri', FORECAST: 'nrr', COUNTBLANK: 'R',
    COUNTIF: 'Rc', COUNTIFS: 'RcRc', SUMIF: 'RcR?', SUMIFS: 'rRcR?c?', AVERAGEIF: 'RcR?', AVERAGEIFS: 'rRc', MAXIFS: 'rRc', MINIFS: 'rRc', MEDIAN: 'r*', MODE: 'r*', 'STDEV.S': 'r*', 'STDEV.P': 'r*',
    'VAR.S': 'r*', 'VAR.P': 'r*', STDEV: 'r*', VAR: 'r*', LARGE: 'ri', SMALL: 'ri', RANK: 'nri?', 'RANK.AVG': 'nri?', AVERAGEA: 'R*', MAXA: 'R*', MINA: 'R*', STDEVA: 'R*', GEOMEAN: 'q', HARMEAN: 'q', AVEDEV: 'r*',
    DEVSQ: 'r*', SKEW: 'r', KURT: 'r', TRIMMEAN: 'rp', 'NORM.DIST': 'nn+l', SUBTOTAL: 'ir*', AGGREGATE: 'iiri?',
  },
  stats_extra: {
    'BINOM.DIST': 'iipl', 'BINOM.DIST.RANGE': 'ipii?', 'BINOM.INV': 'ipp', 'NEGBINOM.DIST': 'iipl', NEGBINOMDIST: 'iip', 'HYPGEOM.DIST': 'iiiil', HYPGEOMDIST: 'iiii', 'POISSON.DIST': 'i+l', 'EXPON.DIST': '++l',
    'WEIBULL.DIST': '+++l', FISHER: 'p', FISHERINV: 'n', STANDARDIZE: 'nn+', PERMUT: 'ii', PERMUTATIONA: 'ii', STEYX: 'rr', 'SKEW.P': 'r', VARA: 'R*', VARPA: 'R*', STDEVPA: 'R*', 'PERCENTILE.EXC': 'rp',
    'QUARTILE.EXC': 'ri', 'PERCENTRANK.INC': 'rni?', 'PERCENTRANK.EXC': 'rni?', PROB: 'rrnn?', 'Z.TEST': 'rn+?', FREQUENCY: 'rr', 'MODE.MULT': 'r', LINEST: 'rr?l?l?', LOGEST: 'qr?l?l?', TREND: 'rr?r?l?', GROWTH: 'qr?r?l?',
  },
  distributions: {
    GAMMA: 'n', GAMMALN: '+', 'GAMMALN.PRECISE': '+', 'GAMMA.DIST': '+++l', 'GAMMA.INV': 'p++', 'BETA.DIST': 'p++ln?n?', BETADIST: 'p++n?n?', 'BETA.INV': 'p++n?n?', ERF: 'nn?', 'ERF.PRECISE': 'n', ERFC: 'n',
    'NORM.INV': 'pn+', 'NORM.S.DIST': 'nl', NORMSDIST: 'n', 'NORM.S.INV': 'p', PHI: 'n', GAUSS: 'n', 'LOGNORM.DIST': '+n+l', LOGNORMDIST: '+n+', 'LOGNORM.INV': 'pn+', 'CHISQ.DIST': '+il', 'CHISQ.DIST.RT': '+i',
    'CHISQ.INV': 'pi', 'CHISQ.INV.RT': 'pi', 'CHISQ.TEST': 'qq', 'T.DIST': 'nil', 'T.DIST.RT': 'ni', 'T.DIST.2T': '+i', TDIST: '+ii', 'T.INV': 'pi', 'T.INV.2T': 'pi', 'T.TEST': 'rrii', 'F.DIST': '+iil', 'F.DIST.RT': '+ii',
    'F.INV': 'pii', 'F.INV.RT': 'pii', 'F.TEST': 'rr', 'CONFIDENCE.NORM': 'p+i', 'CONFIDENCE.T': 'p+i',
  },
  text: {
    FIXED: 'ni?l?', LEN: 't', LEFT: 'ti?', RIGHT: 'ti?', MID: 'tii', FIND: 'tti?', SEARCH: 'tti?', SUBSTITUTE: 'ttti?', REPLACE: 'tiit', TRIM: 't', UPPER: 't', LOWER: 't', PROPER: 't', CLEAN: 't', REPT: 'ti', EXACT: 'tt',
    T: 'v', CHAR: 'i', CODE: 't', VALUE: 't', NUMBERVALUE: 'tt?t?', TEXT: 'nT', TEXTJOIN: 'tlR*', CONCAT: 'R*', TEXTBEFORE: 'tti?i?i?v?', TEXTAFTER: 'tti?i?i?v?', CONCATENATE: 't*',
  },
  text_extra: {
    UNICHAR: 'i', UNICODE: 't', DOLLAR: 'ni?', VALUETOTEXT: 'vi?', ARRAYTOTEXT: 'ai?', ASC: 't', JIS: 't', DBCS: 't', BAHTTEXT: 'n', PHONETIC: 'R', ENCODEURL: 't', TEXTSPLIT: 'tt?t?l?i?v?', LENB: 't', LEFTB: 'ti?', RIGHTB: 'ti?', MIDB: 'tii', FINDB: 'tt', SEARCHB: 'tt', REPLACEB: 'tiit',
  },
  info: { 'ERROR.TYPE': 'v', INFO: 'I', ISFORMULA: 'R', ISNONTEXT: 'v', ISOMITTED: 'v', ISREF: 'R', SHEET: 'R?', SHEETS: 'R?', TYPE: 'v', CELL: 'eR?' },
  finance: {
    FV: 'pinn?i?', PMT: 'pinn?i?', PV: 'pinn?i?', NPER: 'pnnn?i?', NPV: 'pr*', RATE: 'innn?i?p?', IRR: 'rp?', MIRR: 'rpp', XNPV: 'prE', XIRR: 'rEp?', IPMT: 'piinn?i?', PPMT: 'piinn?i?', CUMIPMT: 'pi+iii', CUMPRINC: 'pi+iii',
    ISPMT: 'piin', DB: '++iii?', DDB: '++iin?', VDB: '++iiin?l?', SLN: '++i', SYD: '++ii', EFFECT: 'pi', NOMINAL: 'pi', PDURATION: 'p++', RRI: 'i++', FVSCHEDULE: 'nr', DOLLARDE: 'ni', DOLLARFR: 'ni',
  },
  securities: {
    COUPDAYBS: 'ddmi?', COUPDAYS: 'ddmi?', COUPDAYSNC: 'ddmi?', COUPNCD: 'ddmi?', COUPNUM: 'ddmi?', COUPPCD: 'ddmi?', ACCRINT: 'dddp+mi?l?', ACCRINTM: 'ddp+i?', PRICE: 'ddpp+mi?', PRICEDISC: 'ddp+i?', PRICEMAT: 'dddppi?', YIELD: 'ddp++mi?',
    YIELDDISC: 'dd++i?', YIELDMAT: 'dddp+i?', DISC: 'dd++i?', INTRATE: 'dd++i?', RECEIVED: 'dd+pi?', DURATION: 'ddppmi?', MDURATION: 'ddppmi?', TBILLEQ: 'ddp', TBILLPRICE: 'ddp', TBILLYIELD: 'dd+', ODDFPRICE: 'ddddpp+mi?',
    ODDFYIELD: 'ddddp++mi?', ODDLPRICE: 'dddpp+mi?', ODDLYIELD: 'dddp++mi?', AMORDEGRC: '+dd+ipi?', AMORLINC: '+dd+ipi?', EUROCONVERT: 'nxxl?i?',
  },
  engineering: {
    BIN2DEC: 'h', BIN2HEX: 'hi?', BIN2OCT: 'hi?', DEC2BIN: 'ii?', DEC2HEX: 'ii?', DEC2OCT: 'ii?', HEX2BIN: 'hi?', HEX2DEC: 'h', HEX2OCT: 'hi?', OCT2BIN: 'hi?', OCT2DEC: 'h', OCT2HEX: 'hi?', BITAND: 'ii', BITOR: 'ii', BITXOR: 'ii', BITLSHIFT: 'ii', BITRSHIFT: 'ii',
    DELTA: 'nn?', GESTEP: 'nn?', COMPLEX: 'nnj?', IMABS: 'z', IMAGINARY: 'z', IMARGUMENT: 'z', IMCONJUGATE: 'z', IMCOS: 'z', IMCOSH: 'z', IMCOT: 'z', IMCSC: 'z', IMCSCH: 'z', IMDIV: 'zz', IMEXP: 'z', IMLN: 'z', IMLOG10: 'z', IMLOG2: 'z', IMPOWER: 'zn',
    IMPRODUCT: 'z*', IMREAL: 'z', IMSEC: 'z', IMSECH: 'z', IMSIN: 'z', IMSINH: 'z', IMSQRT: 'z', IMSUB: 'zz', IMSUM: 'z*', IMTAN: 'z', BESSELI: 'ni', BESSELJ: 'ni', BESSELK: '+i', BESSELY: '+i',
  },
  database: { DAVERAGE: 'DFC', DCOUNT: 'DFC', DCOUNTA: 'DFC', DGET: 'DFC', DMAX: 'DFC', DMIN: 'DFC', DPRODUCT: 'DFC', DSTDEV: 'DFC', DSTDEVP: 'DFC', DSUM: 'DFC', DVAR: 'DFC', DVARP: 'DFC' },
  lambda: { MAP: 'rf', BYROW: 'af', BYCOL: 'af', REDUCE: 'nrg', SCAN: 'nrg', MAKEARRAY: 'iig', LET: 'Nnb' },
  grouping: { GROUPBY: 'grouped', PIVOTBY: 'grouped' },
}
