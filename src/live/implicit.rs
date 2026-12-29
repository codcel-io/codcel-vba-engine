//! Whether Excel shows a formula with an `@`: `Range("C1").Formula = "=A1:A3"` takes one of the cells, and
//! `Formula2` of that is `=@A1:A3`.

/// Functions that give one value, for one value of each argument that isn't a range.
const OF_ONE_VALUE: &[&str] = &[
    "SUM", "COUNT", "COUNTA", "AVERAGE", "AVERAGEA", "MIN", "MINA", "MAX", "MAXA", "PRODUCT", "SUMSQ", "MEDIAN", "STDEV", "STDEV.S", "STDEV.P",
    "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP", "SUMPRODUCT", "AND", "OR", "XOR", "CONCAT", "CORREL", "SUBTOTAL", "AGGREGATE", "IF", "IFERROR", "IFNA",
    "LEN", "LEFT", "RIGHT", "MID", "UPPER", "LOWER", "PROPER", "TRIM", "VALUE", "TEXT", "FIND", "SEARCH", "SUBSTITUTE", "REPLACE", "EXACT", "REPT",
    "ABS", "INT", "ROUND", "ROUNDUP", "ROUNDDOWN", "MOD", "SQRT", "SIGN", "POWER", "EXP", "LN", "LOG", "LOG10", "PI", "TRUNC", "CEILING", "FLOOR",
    "YEAR", "MONTH", "DAY", "WEEKDAY", "HOUR", "MINUTE", "SECOND", "DATE", "TIME", "TODAY", "NOW", "EDATE", "EOMONTH", "DATEVALUE", "RAND",
    "ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR", "ISNA", "ISLOGICAL", "NOT", "TRUE", "FALSE", "NA", "VLOOKUP", "HLOOKUP", "LOOKUP", "MATCH", "XMATCH",
    "RANK", "RANK.EQ", "LARGE", "SMALL", "PERCENTILE", "PERCENTILE.INC", "QUARTILE", "QUARTILE.INC", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS",
    "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "COUNTBLANK", "ROWS", "COLUMNS", "TEXTJOIN", "NPV", "IRR", "PMT", "PV", "FV", "NETWORKDAYS",
    "WORKDAY", "CONCATENATE", "CHAR", "CODE",
];

/// Those that take only ranges and values, all of their cells.
const OF_ALL: &[&str] = &[
    "SUM", "COUNT", "COUNTA", "AVERAGE", "AVERAGEA", "MIN", "MINA", "MAX", "MAXA", "PRODUCT", "SUMSQ", "MEDIAN", "STDEV", "STDEV.S", "STDEV.P",
    "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP", "SUMPRODUCT", "AND", "OR", "XOR", "CONCAT", "CORREL",
];

/// Whether argument `index` of `function` is a range.
fn takes_range(function: &str, index: usize) -> bool {
    match function {
        "VLOOKUP" | "HLOOKUP" | "MATCH" | "XMATCH" | "RANK" | "RANK.EQ" => index == 1,
        "LOOKUP" => index == 1 || index == 2,
        "ROWS" | "COLUMNS" | "COUNTIF" | "COUNTBLANK" | "IRR" | "LARGE" | "SMALL" | "PERCENTILE" | "PERCENTILE.INC" | "QUARTILE" | "QUARTILE.INC" => index == 0,
        "SUMIF" | "AVERAGEIF" => index == 0 || index == 2,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => index == 0 || index % 2 == 1,
        "COUNTIFS" => index.is_multiple_of(2),
        "TEXTJOIN" | "AGGREGATE" => index >= 2,
        "NPV" | "SUBTOTAL" => index >= 1,
        "NETWORKDAYS" | "WORKDAY" => index == 2,
        _ => OF_ALL.contains(&function),
    }
}

/// Whether a formula with this pattern (`SUM(«3x1»)`) surely has no `@`: its ranges are where functions take them,
/// and its functions give one value.
pub(super) fn has_none(pattern: &str) -> bool {
    // The functions around a place, and which argument of each it is in.
    let mut within: Vec<(&str, usize)> = Vec::new();
    let (mut at, mut before) = (0, ' ');
    while let Some(c) = pattern[at..].chars().next() {
        let rest = &pattern[at..];
        let mut length = c.len_utf8();
        let is_argument = |length: usize| {
            matches!(before, '(' | ',') && rest[length..].starts_with([',', ')']) && within.last().is_some_and(|(function, index)| takes_range(function, *index))
        };
        match c {
            '"' => length = 1 + rest[1..].find('"').map_or(rest.len() - 1, |end| end + 1),
            '«' => {
                let Some(end) = rest.find('»') else { return false };
                length = end + '»'.len_utf8();
                let shape = &rest[c.len_utf8()..end];
                if !matches!(shape, "c" | "v" | "1x1") && !is_argument(length) {
                    return false;
                }
            }
            '(' => within.push(("", 0)),
            ')' => drop(within.pop()),
            ',' => {
                if let Some(last) = within.last_mut() {
                    last.1 += 1;
                }
            }
            '{' | '[' | '#' | '@' | '!' | '\'' => return false,
            c if c.is_alphabetic() || c == '_' => {
                length = rest.find(|c: char| !(c.is_alphanumeric() || matches!(c, '_' | '.'))).unwrap_or(rest.len());
                let word = &rest[..length];
                if rest[length..].starts_with('(') {
                    if !OF_ONE_VALUE.contains(&word) {
                        return false;
                    }
                    within.push((word, 0));
                    (at, before) = (at + length + 1, '(');
                    continue;
                }
                // A name can be of several cells.
                if !matches!(word, "TRUE" | "FALSE") && !is_argument(length) {
                    return false;
                }
            }
            c if c.is_ascii_digit() => length = rest.find(|c: char| !(c.is_ascii_digit() || c == '.')).unwrap_or(rest.len()),
            _ => {}
        }
        before = pattern[at..at + length].chars().next_back().unwrap_or(' ');
        at += length;
    }
    true
}

#[cfg(test)]
mod tests {
    use super::has_none;

    /// As Excel shows them.
    #[test]
    fn a_range_where_one_value_goes_has_an_at_sign() {
        for (pattern, none) in [
            ("«c»+«c»", true),
            ("SUM(«5x1»)", true),
            ("SUM(«5x1»*«5x1»)", false),
            ("«5x1»*2", false),
            ("SUMIF(«5x1»,2,«5x1»)", true),
            ("SUMIF(«5x1»,«5x1»,«5x1»)", false),
            ("VLOOKUP(2,«5x2»,2,FALSE)", true),
            ("VLOOKUP(«5x1»,«5x2»,2,FALSE)", false),
            ("IFERROR(VLOOKUP(«c»,«:2»,2,FALSE),\"a (b\")", true),
            ("SUM(RATES)", true),
            ("RATES*2", false),
            ("SUM(LARGE(«5x1»,{1,2}))", false),
            ("IF(«c»>1.5E3,«5x1»,0)", false),
            ("SORT(«5x1»)", false),
            ("SUM(«5x1»)/COUNT(«5x1»)", true),
        ] {
            assert_eq!(has_none(pattern), none, "{pattern}");
        }
    }
}
