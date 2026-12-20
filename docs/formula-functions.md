# Formula function reference

Generated from the runtime function registry by `pnpm formula:docs` after building packages. Do not edit this table manually. See [semantics and limitations](formulas.md) before assuming Excel compatibility.

| Function | Signature | Arguments | Evaluation | Description |
| --- | --- | --- | --- | --- |
| ROUNDUP | `ROUNDUP(number, digits)` | 2–2 | scalar | Round away from zero on the shortest decimal representation; digits truncate toward zero. |
| ROUNDDOWN | `ROUNDDOWN(number, digits)` | 2–2 | scalar | Round toward zero on the shortest decimal representation; digits truncate toward zero. |
| CEILING | `CEILING(number, significance)` | 2–2 | scalar | Round to a multiple using legacy sign rules for negative numbers and significance. |
| CEILING.PRECISE | `CEILING.PRECISE(number, [significance])` | 1–2 | scalar | Round up to a multiple of the absolute significance, which defaults to 1. |
| ISO.CEILING | `ISO.CEILING(number, [significance])` | 1–2 | scalar | Round up to a multiple of the absolute significance, which defaults to 1. |
| CEILING.MATH | `CEILING.MATH(number, [significance], [mode])` | 1–3 | scalar | Round up to a multiple. Nonzero mode reverses the direction for negative numbers. |
| TRUNC | `TRUNC(number, [digits])` | 1–2 | scalar | Drop digits toward zero. Defaults to an integer. |
| MROUND | `MROUND(number, multiple)` | 2–2 | scalar | Round to the nearest multiple of the same sign, with ties away from zero. |
| EVEN | `EVEN(number)` | 1–1 | scalar | Round away from zero to an even integer. |
| ODD | `ODD(number)` | 1–1 | scalar | Round away from zero to an odd integer. |
| SIGN | `SIGN(number)` | 1–1 | scalar | Return -1, 0 or 1 according to the sign. |
| SQRT | `SQRT(number)` | 1–1 | scalar | Return the nonnegative square root. |
| EXP | `EXP(number)` | 1–1 | scalar | Raise e to the specified exponent. |
| LN | `LN(number)` | 1–1 | scalar | Return the natural logarithm of a positive number. |
| LOG10 | `LOG10(number)` | 1–1 | scalar | Return the base-10 logarithm of a positive number. |
| PI | `PI()` | 0–0 | scalar | Return the constant pi. |
| RADIANS | `RADIANS(angle)` | 1–1 | scalar | Convert degrees to radians. |
| DEGREES | `DEGREES(angle)` | 1–1 | scalar | Convert radians to degrees. |
| SIN | `SIN(angle)` | 1–1 | scalar | Return the sine of an angle in radians. |
| COS | `COS(angle)` | 1–1 | scalar | Return the cosine of an angle in radians. |
| TAN | `TAN(angle)` | 1–1 | scalar | Return the tangent of an angle in radians. |
| ASIN | `ASIN(number)` | 1–1 | scalar | Return the arcsine in radians for a number from -1 to 1. |
| ACOS | `ACOS(number)` | 1–1 | scalar | Return the arccosine in radians for a number from -1 to 1. |
| ATAN | `ATAN(number)` | 1–1 | scalar | Return the arctangent in radians. |
| ATAN2 | `ATAN2(x_num, y_num)` | 2–2 | scalar | Return the angle in radians from the positive x-axis to (x, y). |
| LOG | `LOG(number, [base])` | 1–2 | scalar | Return the logarithm in a positive base other than 1. The base defaults to 10 when absent. |
| FLOOR | `FLOOR(number, significance)` | 2–2 | scalar | Round to a multiple using legacy sign rules for negative numbers and significance. |
| FLOOR.PRECISE | `FLOOR.PRECISE(number, [significance])` | 1–2 | scalar | Round down to a multiple of the absolute significance, which defaults to 1. |
| FLOOR.MATH | `FLOOR.MATH(number, [significance], [mode])` | 1–3 | scalar | Round down to a multiple. Nonzero mode reverses the direction for negative numbers. |
| INT | `INT(number)` | 1–1 | scalar | Floor to the nearest integer, including negative numbers. |
| MOD | `MOD(number, divisor)` | 2–2 | scalar | Remainder with divisor sign; zero divisor returns DIV/0. |
| QUOTIENT | `QUOTIENT(numerator, denominator)` | 2–2 | scalar | Return the integer part of decimal division, truncated toward zero. |
| FACT | `FACT(number)` | 1–1 | scalar | Return the factorial of a nonnegative integer. |
| FACTDOUBLE | `FACTDOUBLE(number)` | 1–1 | scalar | Return the product of positive integers of the same parity up to the given integer. |
| COMBIN | `COMBIN(number, number_chosen)` | 2–2 | scalar | Count unordered selections without repetition. |
| COMBINA | `COMBINA(number, number_chosen)` | 2–2 | scalar | Count unordered selections with repetition. |
| IFNA | `IFNA(value, fallback)` | 2–2 | lazy | Evaluate fallback only for the NA error. |
| IFS | `IFS(test, value, ...)` | 2–254 (additional pairs) | lazy | Evaluate pairs in order and return the first matching scalar value; no match returns NA. |
| SWITCH | `SWITCH(expression, value, result, ...)` | 3–254 | switch | Return the first matching result or an optional final default. No match without a default returns NA. |
| CHOOSE | `CHOOSE(index_num, value1, [value2], ...)` | 2–255 | switch | Select and evaluate one scalar choice by its one-based, truncated index. |
| DATE | `DATE(year, month, day)` | 3–3 | scalar | Construct a serial in the workbook date system, normalizing month/day overflow. |
| DATEVALUE | `DATEVALUE(date_text)` | 1–1 | scalar | Convert an ISO date or local date-time string to a whole workbook date serial. |
| YEAR | `YEAR(serial)` | 1–1 | scalar | Gregorian year in the workbook date system. |
| TODAY | `TODAY()` | 0–0 | scalar | Current UTC date as a workbook date serial. |
| NOW | `NOW()` | 0–0 | scalar | Current UTC date and time as a workbook date serial. |
| MONTH | `MONTH(serial)` | 1–1 | scalar | Month number in the workbook date system. |
| DAY | `DAY(serial)` | 1–1 | scalar | Day of month, including the 1900 compatibility leap day. |
| WORKDAY | `WORKDAY(start_date, days, [holidays])` | 2–3 | calendar | Shift by whole working days, excluding Saturdays, Sundays and optional holidays. |
| NETWORKDAYS | `NETWORKDAYS(start_date, end_date, [holidays])` | 2–3 | calendar | Count working days between two dates inclusive, with optional holidays. |
| WORKDAY.INTL | `WORKDAY.INTL(start_date, days, [weekend], [holidays])` | 2–4 | calendar | Shift by whole working days with a custom weekend and optional holidays. |
| NETWORKDAYS.INTL | `NETWORKDAYS.INTL(start_date, end_date, [weekend], [holidays])` | 2–4 | calendar | Count working days inclusive with a custom weekend and optional holidays. |
| DAYS | `DAYS(end, start)` | 2–2 | scalar | Subtract date serials; ISO date text is supported, ambiguous locale text is not. |
| DATEDIF | `DATEDIF(start_date, end_date, unit)` | 3–3 | scalar | Count complete days, months or years with D, M or Y, or return the remainder with MD, YM or YD. |
| DAYS360 | `DAYS360(start_date, end_date, [method])` | 2–3 | scalar | Count days on a 360-day calendar. FALSE uses the US method; TRUE uses the European method. |
| YEARFRAC | `YEARFRAC(start_date, end_date, [basis])` | 2–3 | scalar | Return the whole-day interval as a fraction of a year. Bases 0–4 are US 30/360, actual/actual, actual/360, actual/365 and European 30/360. |
| EDATE | `EDATE(start_date, months)` | 2–2 | scalar | Shift by calendar months and clamp to the last day of shorter months. |
| EOMONTH | `EOMONTH(start_date, months)` | 2–2 | scalar | Return the last day of the shifted calendar month. |
| TIME | `TIME(hour, minute, second)` | 3–3 | scalar | Build a time fraction from whole units, wrapping at midnight. |
| WEEKDAY | `WEEKDAY(serial, [return_type])` | 1–2 | scalar | Weekday number with a configurable starting day and numbering base. |
| WEEKNUM | `WEEKNUM(serial, [return_type])` | 1–2 | scalar | Calendar week number with a configurable week start or ISO mode. |
| ISOWEEKNUM | `ISOWEEKNUM(serial)` | 1–1 | scalar | ISO week number for a Monday-starting week. |
| TIMEVALUE | `TIMEVALUE(time_text)` | 1–1 | scalar | Parse a 24-hour clock time as a day fraction. |
| HOUR | `HOUR(serial)` | 1–1 | scalar | Hour of the time rounded to the nearest second. |
| MINUTE | `MINUTE(serial)` | 1–1 | scalar | Minute of the time rounded to the nearest second. |
| SECOND | `SECOND(serial)` | 1–1 | scalar | Second of the time rounded to the nearest second. |
| SUMPRODUCT | `SUMPRODUCT(array1, [array2], ...)` | 1–255 | sumproduct | Sum products of corresponding entries in equally shaped ranges. |
| SUMIF | `SUMIF(range, criterion, [sumRange])` | 2–3 | conditional | Sum matching numeric cells; optional value range extends from its top-left. |
| SUMIFS | `SUMIFS(sumRange, criteriaRange, criterion, ...)` | 3–255 (additional pairs) | conditional | Sum numeric cells matching every criterion; shapes must agree. |
| COUNTBLANK | `COUNTBLANK(range)` | 1–1 | conditional | Count blanks and empty text in a referenced range. |
| COUNTIF | `COUNTIF(range, criterion)` | 2–2 | conditional | Count matching cells with case-insensitive criteria and escaped wildcards. |
| COUNTIFS | `COUNTIFS(criteriaRange, criterion, ...)` | 2–254 (additional pairs) | conditional | Count cells matching every criterion; shapes must agree. |
| AVERAGEIF | `AVERAGEIF(range, criterion, [averageRange])` | 2–3 | conditional | Average matching numeric cells; no numeric matches returns DIV/0. |
| AVERAGEIFS | `AVERAGEIFS(averageRange, criteriaRange, criterion, ...)` | 3–255 (additional pairs) | conditional | Average numeric cells matching every criterion; shapes must agree. |
| MINIFS | `MINIFS(minRange, criteriaRange, criterion, ...)` | 3–253 (additional pairs) | conditional | Find the smallest numeric cell matching every criterion. Returns zero without numeric matches. |
| MAXIFS | `MAXIFS(maxRange, criteriaRange, criterion, ...)` | 3–253 (additional pairs) | conditional | Find the largest numeric cell matching every criterion. Returns zero without numeric matches. |
| ADDRESS | `ADDRESS(row_num, column_num, [abs_num], [a1], [sheet_text])` | 2–5 | scalar | Return A1 or R1C1 address text with optional anchors and a sheet qualifier. |
| VAR.P | `VAR.P(number1, ...)` | 1–254 | aggregate | Calculate the population variance of numeric values. |
| VAR.S | `VAR.S(number1, ...)` | 1–254 | aggregate | Calculate the sample variance of numeric values. |
| STDEV.P | `STDEV.P(number1, ...)` | 1–254 | aggregate | Calculate the population standard deviation of numeric values. |
| STDEV.S | `STDEV.S(number1, ...)` | 1–254 | aggregate | Calculate the sample standard deviation of numeric values. |
| VARP | `VARP(number1, ...)` | 1–255 | aggregate | Compatibility name for VAR.P. |
| VAR | `VAR(number1, ...)` | 1–255 | aggregate | Compatibility name for VAR.S. |
| STDEVP | `STDEVP(number1, ...)` | 1–255 | aggregate | Compatibility name for STDEV.P. |
| STDEV | `STDEV(number1, ...)` | 1–255 | aggregate | Compatibility name for STDEV.S. |
| MEDIAN | `MEDIAN(number1, ...)` | 1–255 | lookup | Return the middle value, averaging the two middle values when the numerical list has an even length. |
| LARGE | `LARGE(array, k)` | 2–2 | lookup | Return the kth largest value, counting duplicates. |
| SMALL | `SMALL(array, k)` | 2–2 | lookup | Return the kth smallest value, counting duplicates. |
| PERCENTILE.INC | `PERCENTILE.INC(array, k)` | 2–2 | lookup | Interpolate a percentile between the minimum and maximum. |
| PERCENTILE.EXC | `PERCENTILE.EXC(array, k)` | 2–2 | lookup | Interpolate a percentile using the exclusive rank positions. |
| PERCENTILE | `PERCENTILE(array, k)` | 2–2 | lookup | Compatibility name for PERCENTILE.INC. |
| QUARTILE.INC | `QUARTILE.INC(array, quart)` | 2–2 | lookup | Interpolate a quartile from minimum through maximum. |
| QUARTILE.EXC | `QUARTILE.EXC(array, quart)` | 2–2 | lookup | Interpolate a quartile using the exclusive rank positions. |
| QUARTILE | `QUARTILE(array, quart)` | 2–2 | lookup | Compatibility name for QUARTILE.INC. |
| RANK | `RANK(number, ref, [order])` | 2–3 | lookup | Return the first rank in a numerical list. Nonzero order ranks ascending. |
| RANK.EQ | `RANK.EQ(number, ref, [order])` | 2–3 | lookup | Return the first rank occupied by equal values. |
| RANK.AVG | `RANK.AVG(number, ref, [order])` | 2–3 | lookup | Return the average of the ranks occupied by equal values. |
| INDEX | `INDEX(range, row, [column])` | 2–3 | lookup | Return one cell; positive scalar indices only. |
| MATCH | `MATCH(value, vector, [matchType])` | 2–3 | lookup | Exact/wildcard or ordered approximate match. A missing match type defaults to 1; an empty slot uses 0. |
| VLOOKUP | `VLOOKUP(value, table, column, [approximate])` | 3–4 | lookup | Exact/wildcard or ordered approximate match. A missing option defaults to approximate; an empty slot uses exact. |
| HLOOKUP | `HLOOKUP(value, table, row, [approximate])` | 3–4 | lookup | Search the first row for an exact, wildcard or ordered approximate match and return a cell below it. |
| XLOOKUP | `XLOOKUP(value, vector, results, [missing], [matchMode], [searchMode])` | 3–6 | lookup | Search for a scalar result by exact, nearest or wildcard match. Empty optional arguments default to #N/A on a miss, exact matching and forward search. |
| XMATCH | `XMATCH(value, vector, [matchMode], [searchMode])` | 2–4 | lookup | Return the matching 1-based position with exact, nearest, wildcard or sorted binary lookup. |
| TRUE | `TRUE()` | 0–0 | scalar | Return the logical value true. |
| FALSE | `FALSE()` | 0–0 | scalar | Return the logical value false. |
| ISBLANK | `ISBLANK(value)` | 1–1 | predicate | Test whether the scalar value is blank. |
| ISNUMBER | `ISNUMBER(value)` | 1–1 | predicate | Test whether the value is a number. |
| ISTEXT | `ISTEXT(value)` | 1–1 | predicate | Test whether the value is text. |
| ISNONTEXT | `ISNONTEXT(value)` | 1–1 | predicate | Test whether the value has a type other than text. |
| ISLOGICAL | `ISLOGICAL(value)` | 1–1 | predicate | Test whether the value is logical. |
| ISERROR | `ISERROR(value)` | 1–1 | predicate | Test whether the value is a spreadsheet error. |
| ISERR | `ISERR(value)` | 1–1 | predicate | Test for a spreadsheet error other than #N/A. |
| ISNA | `ISNA(value)` | 1–1 | predicate | Test for #N/A. |
| TYPE | `TYPE(value)` | 1–1 | predicate | Identify the evaluated scalar as a number (1), text (2), logical value (4), or error (16). |
| ERROR.TYPE | `ERROR.TYPE(error_val)` | 1–1 | predicate | Return the spreadsheet error code number, or #N/A for an unrecognized error or non-error value. |
| LEFT | `LEFT(text, [count])` | 1–2 | scalar | Leading Unicode code points; count defaults to 1. |
| RIGHT | `RIGHT(text, [count])` | 1–2 | scalar | Trailing Unicode code points; count defaults to 1. |
| MID | `MID(text, start, count)` | 3–3 | scalar | Unicode code-point substring from a 1-based position. |
| LEN | `LEN(text)` | 1–1 | scalar | Count Unicode code points, not grapheme clusters. |
| TRIM | `TRIM(text)` | 1–1 | scalar | Remove leading/trailing ASCII spaces and collapse repeated ASCII spaces. |
| UPPER | `UPPER(text)` | 1–1 | scalar | Locale-independent Unicode uppercase. |
| LOWER | `LOWER(text)` | 1–1 | scalar | Locale-independent Unicode lowercase. |
| PROPER | `PROPER(text)` | 1–1 | scalar | Capitalize the start of each Unicode word. |
| T | `T(value)` | 1–1 | scalar | Keep text and return empty text for other scalar values. |
| N | `N(value)` | 1–1 | scalar | Keep numbers, convert logical values to 1 or 0, and return 0 for text or blanks. |
| EXACT | `EXACT(text1, text2)` | 2–2 | scalar | Compare text with case and spacing preserved. |
| NUMBERVALUE | `NUMBERVALUE(text, [decimal_separator], [group_separator])` | 1–3 | scalar | Convert numeric text with explicit separators. Defaults to a decimal point and comma grouping. |
| UNICODE | `UNICODE(text)` | 1–1 | scalar | Return the code point of the first character. |
| UNICHAR | `UNICHAR(number)` | 1–1 | scalar | Return the Unicode character for a code point. |
| CLEAN | `CLEAN(text)` | 1–1 | scalar | Remove ASCII control characters U+0000 to U+001F. |
| SUBSTITUTE | `SUBSTITUTE(text, old_text, new_text, [instance_num])` | 3–4 | scalar | Replace literal, case-sensitive matches, or a single 1-based occurrence. |
| REPLACE | `REPLACE(old_text, start_num, num_chars, new_text)` | 4–4 | scalar | Replace text at a 1-based Unicode code-point position. |
| REPT | `REPT(text, number_times)` | 2–2 | scalar | Repeat text a whole number of times within the text output limit. |
| FIND | `FIND(find_text, within_text, [start_num])` | 2–3 | scalar | Find literal text with case sensitivity and return a 1-based Unicode position. |
| SEARCH | `SEARCH(find_text, within_text, [start_num])` | 2–3 | scalar | Find text case-insensitively using optional wildcards and return a 1-based Unicode position. |
| TEXTBEFORE | `TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])` | 2–6 | delimiter | Return text before the selected literal delimiter. A negative instance searches from the end. |
| TEXTAFTER | `TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])` | 2–6 | delimiter | Return text after the selected literal delimiter. A negative instance searches from the end. |
| CONCAT | `CONCAT(text, ...)` | 1–253 | text | Concatenate scalars/ranges in row-major order; 32767 UTF-16 code-unit output limit. |
| TEXTJOIN | `TEXTJOIN(delimiter, ignoreEmpty, text, ...)` | 3–254 | text | Join scalar/range text with a scalar delimiter; at most 252 text arguments. |
| FIXED | `FIXED(number, [decimals], [no_commas])` | 1–3 | scalar | Round and return decimal text with optional comma grouping. The default is two decimal places. |
| DOLLAR | `DOLLAR(number, [decimals])` | 1–2 | scalar | Round and return US dollar text with parentheses for negative amounts. The default is two decimal places. |
| SUM | `SUM(value, ...)` | 1–255 | aggregate | Sum numeric values. |
| PRODUCT | `PRODUCT(number1, ...)` | 1–255 | aggregate | Multiply numeric values. |
| SUMSQ | `SUMSQ(number1, ...)` | 1–255 | aggregate | Sum the squares of numeric values. |
| GCD | `GCD(number, ...)` | 1–255 | aggregate | Find the greatest common divisor of nonnegative values truncated to integers. |
| LCM | `LCM(number, ...)` | 1–255 | aggregate | Find the least common multiple of nonnegative values truncated to integers. |
| AVERAGE | `AVERAGE(value, ...)` | 1–255 | aggregate | Mean of numeric values. |
| MIN | `MIN(value, ...)` | 1–255 | aggregate | Smallest numeric value, or zero. |
| MAX | `MAX(value, ...)` | 1–255 | aggregate | Largest numeric value, or zero. |
| COUNT | `COUNT(value, ...)` | 1–255 | aggregate | Count numbers; direct logical and numeric text arguments also count. |
| COUNTA | `COUNTA(value, ...)` | 1–255 | aggregate | Count nonblank values, including empty text and errors. |
| IF | `IF(test, whenTrue, [whenFalse])` | 2–3 | lazy | Evaluate only the selected branch; omitted false branch returns false. |
| IFERROR | `IFERROR(value, fallback)` | 2–2 | lazy | Evaluate fallback only for an error. |
| AND | `AND(value, ...)` | 1–255 | aggregate | All logical values must be true; referenced text and blanks are ignored. |
| OR | `OR(value, ...)` | 1–255 | aggregate | At least one logical value must be true; referenced text and blanks are ignored. |
| XOR | `XOR(value, ...)` | 1–254 | aggregate | Return true for an odd number of true values; referenced text and blanks are ignored. |
| NOT | `NOT(value)` | 1–1 | scalar | Invert a logical value. |
| ROUND | `ROUND(number, digits)` | 2–2 | scalar | Round halfway away from zero; digits truncate toward zero. |
| ABS | `ABS(number)` | 1–1 | scalar | Absolute numeric value. |
