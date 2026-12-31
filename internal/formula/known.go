package formula

import (
	"sort"
	"strings"
)

// classic lists worksheet functions stored without a prefix. Include the
// regional names in [MS-XLSB] Ftab, not its Excel 4 macro commands, and the
// four unprefixed extensions in [MS-XLSX] Functions. Together with future
// this is the worksheet catalogue, not just what the calculator computes.
var classic = setOf(`
	ABS ACCRINT ACCRINTM ACOS ACOSH ADDRESS AMORDEGRC AMORLINC AND AREAS ASC ASIN
	ASINH ATAN ATAN2 ATANH AVEDEV AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS BAHTTEXT
	BESSELI BESSELJ BESSELK BESSELY BETADIST BETAINV BIN2DEC BIN2HEX BIN2OCT
	BINOMDIST CALL CEILING CELL CHAR CHIDIST CHIINV CHITEST CHOOSE CLEAN CODE
	COLUMN COLUMNS COMBIN COMPLEX CONCATENATE CONFIDENCE CONVERT CORREL COS COSH
	COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD
	COUPNUM COUPPCD COVAR CRITBINOM CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY
	CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE CUMIPMT CUMPRINC DATE DATEDIF DATESTRING
	DATEVALUE DAVERAGE DAY DAYS360 DB DBCS DCOUNT DCOUNTA DDB DEC2BIN DEC2HEX
	DEC2OCT DEGREES DELTA DEVSQ DGET DISC DMAX DMIN DOLLAR DOLLARDE DOLLARFR
	DPRODUCT DSTDEV DSTDEVP DSUM DURATION DVAR DVARP ECMA.CEILING EDATE EFFECT EOMONTH ERF ERFC
	ERROR.TYPE EUROCONVERT EVEN EXACT EXP EXPONDIST FACT FACTDOUBLE FALSE FDIST
	FIND FINDB FINV FISHER FISHERINV FIXED FLOOR FORECAST FREQUENCY FTEST FV
	FVSCHEDULE GAMMADIST GAMMAINV GAMMALN GCD GEOMEAN GESTEP GETPIVOTDATA GROWTH
	HARMEAN HEX2BIN HEX2DEC HEX2OCT HLOOKUP HOUR HYPERLINK HYPGEOMDIST IF IFERROR
	IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2
	IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM INDEX INDIRECT INFO INT
	INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA
	ISNONTEXT ISNUMBER ISO.CEILING ISODD ISPMT ISREF ISTEXT ISTHAIDIGIT JIS KURT LARGE LCM LEFT LEFTB LEN
	LENB LINEST LN LOG LOG10 LOGEST LOGINV LOGNORMDIST LOOKUP LOWER MATCH MAX MAXA
	MDETERM MDURATION MEDIAN MID MIDB MIN MINA MINUTE MINVERSE MIRR MMULT MOD MODE
	MONTH MROUND MULTINOMIAL N NA NEGBINOMDIST NETWORKDAYS NETWORKDAYS.INTL NOMINAL NORMDIST NORMINV
	NORMSDIST NORMSINV NOT NOW NPER NPV NUMBERSTRING OCT2BIN OCT2DEC OCT2HEX ODD ODDFPRICE
	ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PEARSON PERCENTILE PERCENTRANK PERMUT
	PHONETIC PI PMT POISSON POWER PPMT PRICE PRICEDISC PRICEMAT PROB PRODUCT
	PROPER PV QUARTILE QUOTIENT RADIANS RAND RANDBETWEEN RANK RATE RECEIVED
	REGISTER.ID REPLACE REPLACEB REPT RIGHT RIGHTB ROMAN ROUND ROUNDBAHTDOWN ROUNDBAHTUP ROUNDDOWN ROUNDUP
	ROW ROWS RSQ RTD SEARCH SEARCHB SECOND SERIESSUM SIGN SIN SINH SKEW SLN SLOPE
	SMALL SQL.REQUEST SQRT SQRTPI STANDARDIZE STDEV STDEVA STDEVP STDEVPA STEYX
	SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2
	SUMXMY2 SYD T TAN TANH TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXT THAIDAYOFWEEK
	THAIDIGIT THAIMONTHOFYEAR THAINUMSOUND THAINUMSTRING THAISTRINGLENGTH THAIYEAR
	TIME TIMEVALUE TINV TODAY TRANSPOSE TREND TRIM TRIMMEAN TRUE TRUNC TTEST TYPE UPPER USDOLLAR VALUE VAR
	VARA VARP VARPA VDB VLOOKUP WEEKDAY WEEKNUM WEIBULL WORKDAY WORKDAY.INTL XIRR XNPV YEAR
	YEARFRAC YIELD YIELDDISC YIELDMAT ZTEST`)

// IsFunction recognizes the catalogue and calls marked in the file as
// newer functions or add-ins, even those the catalogue does not yet name.
func IsFunction(name string) bool {
	return listed(bare(name)) || hasMark(name, xlfn) || hasMark(name, xll)
}

func listed(name string) bool {
	n := strings.ToUpper(name)
	_, fut := future[n]
	return classic[n] || fut
}

// UnknownFunctions lists called names that are neither Excel functions,
// LET/LAMBDA names, nor accepted by isName (workbook names, which can hold
// LAMBDAs). Excel shows #NAME? for these.
func UnknownFunctions(f string, isName func(string) bool) []string {
	ts := lex(f)
	params := lambdaParams(ts)
	var out []string
	seen := map[string]bool{}
	for i, t := range ts {
		if !t.call || i > 0 && ts[i-1].text == "!" {
			continue
		}
		n := strings.ToUpper(bare(t.text))
		if IsFunction(n) || params[n] || seen[n] || isName != nil && isName(bare(t.text)) {
			continue
		}
		seen[n] = true
		out = append(out, bare(t.text))
	}
	return out
}

// Functions lists the worksheet catalogue, by plain name.
func Functions() []string {
	out := make([]string, 0, len(classic)+len(future))
	for f := range classic {
		out = append(out, f)
	}
	for f := range future {
		out = append(out, f)
	}
	sort.Strings(out)
	return out
}

// CalledFunctions lists the functions a formula calls, by BareName, upper
// case, including a LAMBDA kept in a workbook name and a function passed by
// name. MAP(A1,_xleta.ENCODEURL) needs Excel just as ENCODEURL(A1) does.
func CalledFunctions(f string) []string {
	buf := tokens.get()
	ts := lexInto(*buf, f)
	defer tokens.put(buf, ts)
	var out []string
	seen := map[string]bool{}
	for i, t := range ts {
		if !t.word || i > 0 && ts[i-1].text == "!" {
			continue
		}
		n := ByName(t.text)
		if t.call && !ownCall(t) {
			n = strings.ToUpper(bare(t.text))
		}
		if n != "" && !seen[n] {
			seen[n] = true
			out = append(out, n)
		}
	}
	return out
}

// GivesArg tells whether a formula gives a function an n-th argument, somewhere:
// ADDRESS(1,1,1,1,B1) its fifth, a sheet's name.
func GivesArg(f, fn string, n int) bool {
	ts := lex(f)
	for i, t := range ts {
		if t.call && strings.EqualFold(bare(t.text), fn) && len(topLevelArgs(ts, i+1)) >= n {
			return true
		}
	}
	return false
}
