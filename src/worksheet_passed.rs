//! What Excel gets when VBA passes a Date or a Currency to a worksheet function. Only a parameter with a type of its own
//! gets the value; to the others it is text, as US English writes it, or as the region does when it is an item of an
//! array. A function that wants a number reads the number back from the text, to the second or the cent. (Measured in
//! Excel 16; the types are those of its type library.)

use crate::convert::c_str;
use crate::error::{VbaError, VbaResult};
use crate::variant::{Array, Variant};

/// The members of `WorksheetFunction` with parameters that are a Double (`D`) or a String (`S`), and which those are.
const TYPED: &[(&str, &str)] = &[
    ("--D", "prob"),
    ("--DD", "t_test ttest"),
    ("-D", "index large percentile percentile_exc percentile_inc percentrank percentrank_exc percentrank_inc quartile quartile_exc quartile_inc small trimmean z_test ztest"),
    ("-DD", "mirr"),
    ("-S", "text"),
    ("D", "acos acosh acot acoth asin asinh atanh bahttext ceiling_math ceiling_precise cosh cot coth csc csch degrees dollar even fact fisher fisherinv fixed floor_math floor_precise forecast gamma gammaln gammaln_precise gauss iso_ceiling isoweeknum ln log log10 munit norm_s_dist norm_s_inv normsdist normsinv npv odd phi radians rank rank_avg rank_eq roman roundbahtdown roundbahtup sec sech sinh subtotal tanh thaidayofweek thaimonthofyear thainumsound thainumstring thaiyear unichar"),
    ("DD", "aggregate atan2 base bitand bitlshift bitor bitrshift bitxor ceiling chidist chiinv chisq_dist chisq_dist_rt chisq_inv chisq_inv_rt combin combina dummy21 expon_dist expondist floor permut permutationa poisson poisson_dist power round rounddown roundup t_dist t_dist_2t t_dist_rt t_inv t_inv_2t tinv usdollar"),
    ("DDD", "beta_dist beta_inv betadist betainv binom_dist binom_dist_range binom_inv binomdist confidence confidence_norm confidence_t critbinom f_dist f_dist_rt f_inv f_inv_rt fdist finv fv gamma_dist gamma_inv gammadist gammainv loginv lognorm_dist lognorm_inv lognormdist negbinom_dist negbinomdist norm_dist norm_inv normdist norminv nper pduration pmt pv rate rri sln standardize tdist weibull weibull_dist"),
    ("DDDD", "db ddb hypgeom_dist hypgeomdist ipmt ispmt ppmt syd"),
    ("DDDDD", "vdb"),
    ("S", "arabic asc clean dbcs encodeurl isthaidigit proper thaidigit thaistringlength trim unicode webservice"),
    ("SD", "decimal rept"),
    ("SDDS", "replace replaceb"),
    ("SS", "filterxml find findb search searchb"),
    ("SSS", "numbervalue substitute"),
];

/// Functions that take a text for what it is, and not for the number in it: their parameters from the first to the last of
/// these, from 0.
const TAKES_TEXT: &[(&str, usize, usize)] = &[
    ("match", 0, 0), ("xmatch", 0, 0), ("vlookup", 0, 0), ("hlookup", 0, 0), ("lookup", 0, 0), ("xlookup", 0, 0), ("xlookup", 3, 3),
    ("iferror", 0, 1), ("ifna", 0, 1), ("choose", 1, 254), ("istext", 0, 0), ("isnontext", 0, 0), ("isnumber", 0, 0), ("concat", 0, 254),
    ("textjoin", 0, 0), ("textjoin", 2, 254), ("transpose", 0, 0), ("unique", 0, 0), ("sort", 0, 0), ("sortby", 0, 0), ("filter", 0, 0),
    ("filter", 2, 2), ("index", 0, 0), ("sumproduct", 0, 254), ("mmult", 0, 1), ("trend", 0, 2), ("growth", 0, 2), ("linest", 0, 1),
    ("logest", 0, 1), ("and", 0, 254), ("or", 0, 254), ("xor", 0, 254),
];

/// The arguments as Excel gets them; None when it gets them as they are.
pub(crate) fn as_passed(name: &str, args: &[Variant], is_typed: bool) -> VbaResult<Option<Vec<Variant>>> {
    let is_text = |value: &Variant| matches!(value, Variant::Date(_) | Variant::Currency(_));
    let changes = |arg: &Variant| match arg {
        Variant::Array(array) => array.items.iter().any(is_text),
        value => is_text(value),
    };
    if !args.iter().any(changes) {
        return Ok(None);
    }
    let name = name.to_ascii_lowercase();
    let types = TYPED.iter().find(|(_, names)| names.split(' ').any(|n| n == name)).map_or("", |(types, _)| types);
    let passed = args.iter().enumerate().map(|(i, arg)| match arg {
        arg if !changes(arg) => Ok(arg.clone()),
        Variant::Array(array) => {
            let items = array.items.iter().map(|item| if is_text(item) { in_region(item) } else { Ok(item.clone()) });
            Ok(Variant::Array(Box::new(Array { items: items.collect::<VbaResult<_>>()?, ..(**array).clone() })))
        }
        value => {
            let kind = types.as_bytes().get(i);
            match kind {
                Some(b'D') if is_typed => return crate::convert::c_dbl(value).map(Variant::Double),
                Some(b'S') if is_typed => return c_str(value).map(Variant::String),
                _ => {}
            }
            let takes_text = kind == Some(&b'S') || TAKES_TEXT.iter().any(|(n, first, last)| *n == name && (*first..=*last).contains(&i));
            if takes_text { Ok(in_english(value)?.into()) } else { Ok(Variant::Double(read_back(value)?)) }
        }
    });
    passed.collect::<VbaResult<_>>().map(Some)
}

/// The holidays of `WorkDay` and `NetworkDays` with the dates in the texts of an array, which Excel reads month first
/// whatever the region they were written in: 3 April from a UK `Date` is 4 March, and 14 April is an error.
pub(crate) fn holidays_read(name: &str, args: &[Variant]) -> Option<Vec<Variant>> {
    let at = match name {
        "workday" | "networkdays" => 2,
        "workday_intl" | "networkdays_intl" => 3,
        _ => return None,
    };
    let Some(Variant::Array(array)) = args.get(at) else { return None };
    let read = |item: &Variant| match item {
        Variant::String(text) => month_first(&text.to_string_lossy()).unwrap_or_else(|| item.clone()),
        other => other.clone(),
    };
    let mut args = args.to_vec();
    args[at] = Variant::Array(Box::new(Array { items: array.items.iter().map(read).collect(), ..(**array).clone() }));
    Some(args)
}

/// The day in `4/14/2026`, or in that and a time, and `#VALUE!` for `14/4/2026`. `None` for other text.
fn month_first(text: &str) -> Option<Variant> {
    let (date, time) = text.trim().split_once(' ').unwrap_or((text.trim(), ""));
    if !time.is_empty() && !time.contains(':') {
        return None;
    }
    let mut parts = date.split('/').map(|part| part.parse::<u32>().ok());
    let (month, day, year) = (parts.next()??, parts.next()??, parts.next()??);
    if parts.next().is_some() || !(1900..=9999).contains(&year) {
        return None;
    }
    let Some(date) = chrono::NaiveDate::from_ymd_opt(year as i32, month, day) else {
        return Some(Variant::Error(2015));
    };
    let serial = (date - chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?).num_days() as f64;
    Some(Variant::Double(if serial < 61.0 { serial - 1.0 } else { serial }))
}

/// The day and the second of a Date, as Excel writes it, and whether it writes the time. One that rounds to midnight is that
/// of the same day.
fn moment(serial: f64) -> VbaResult<(f64, u32, bool)> {
    if serial < 0.0 {
        return Err(VbaError::invalid_call());
    }
    let seconds = ((serial - serial.floor()) * 86_400.0).round() as u32;
    Ok((serial.floor(), seconds % 86_400, serial < 1.0 || serial.fract() != 0.0))
}

/// The number in the text Excel gets.
fn read_back(value: &Variant) -> VbaResult<f64> {
    Ok(match value {
        Variant::Date(serial) => {
            let (day, seconds, _) = moment(*serial)?;
            day + f64::from(seconds) / 86_400.0
        }
        Variant::Currency(c) => cents(c.0),
        other => crate::convert::c_dbl(other)?,
    })
}

/// Rounded half away from zero.
fn cents(ten_thousandths: i64) -> f64 {
    let cents = (ten_thousandths.unsigned_abs().saturating_add(50) / 100) as f64 / 100.0;
    if ten_thousandths < 0 && cents != 0.0 { -cents } else { cents }
}

/// The Date of VBA with the day Excel has under this number: the two calendars differ before March 1900.
fn day_of(day: f64) -> f64 {
    if day < 60.0 { day + 1.0 } else { day }
}

fn in_english(value: &Variant) -> VbaResult<String> {
    let serial = match value {
        Variant::Currency(c) => {
            let text = format!("${}", crate::entry::grouped(cents(c.0).abs()));
            return Ok(if c.0 < 0 { format!("({text})") } else { format!("{text} ") });
        }
        Variant::Date(serial) => *serial,
        other => return Ok(c_str(other)?.to_string_lossy()),
    };
    let (day, seconds, has_time) = moment(serial)?;
    let mut parts = Vec::new();
    if day == 60.0 {
        parts.push("2/29/1900".to_string());
    } else if day > 0.0 {
        let date = crate::dates::serial_date(day_of(day));
        parts.push(date.format("%-m/%-d/%Y").to_string());
    }
    if has_time {
        let hour = seconds / 3600;
        let half = if hour < 12 { "AM" } else { "PM" };
        parts.push(format!("{}:{:02}:{:02} {half}", (hour + 11) % 12 + 1, seconds / 60 % 60, seconds % 60));
    }
    Ok(parts.join("  "))
}

fn in_region(value: &Variant) -> VbaResult<Variant> {
    let serial = match value {
        Variant::Currency(c) => return Ok(crate::cells::shown(&Variant::Double(c.to_f64()), crate::entry::MONEY[2], 255).into()),
        Variant::Date(serial) => *serial,
        other => return Ok(other.clone()),
    };
    let (day, seconds, has_time) = moment(serial)?;
    let mut parts = Vec::new();
    if day > 0.0 {
        let text = c_str(&Variant::Date(day_of(day)))?.to_string_lossy();
        parts.push(if day == 60.0 { text.replacen("28", "29", 1) } else { text });
    }
    if has_time {
        parts.push(c_str(&Variant::Date(f64::from(seconds) / 86_400.0))?.to_string_lossy());
    }
    Ok(parts.join("  ").into())
}
