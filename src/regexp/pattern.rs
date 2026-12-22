//! VBScript's regular expressions: a pattern compiled to a small program, and
//! the backtracking matcher that runs it.
//!
//! The rules are those Excel showed (corpus `semantics/regexp`), which differ
//! from JavaScript's: `\s`, `\w`, `\d` and `\b` know only ASCII; `.` is
//! anything but a line feed; `^` and `$` in MultiLine mode stop at each CR and
//! each LF; a back-reference to a group not opened yet is an octal escape; a
//! group keeps what it held from one repeat to the next; lookbehind, named
//! groups and inline flags are errors. Text is matched by UTF-16 unit.

use crate::error::{VbaError, VbaResult, OUT_OF_STACK};

pub const SYNTAX: i32 = 5017;
pub const NOTHING_TO_REPEAT: i32 = 5018;
pub const UNCLOSED_CLASS: i32 = 5019;
pub const UNCLOSED_GROUP: i32 = 5020;
pub const BAD_RANGE: i32 = 5021;

/// Groups inside groups: more is error 28 (the parser calls itself).
const MAX_DEPTH: usize = 200;
/// Steps one search may take. A pattern like `(a+)+$` can take exponentially
/// many; VBScript would hang, this stops with error 28.
const MAX_STEPS: u64 = 50_000_000;
/// Places to go back to that one search may hold (about 100 MB).
const MAX_STACK: usize = 4_000_000;

#[derive(Debug, Clone, Default)]
struct Set {
    /// Inclusive ranges of units.
    ranges: Vec<(u16, u16)>,
    negated: bool,
}

impl Set {
    fn contains(&self, unit: u16, ignore_case: bool) -> bool {
        let holds = |u: u16| self.ranges.iter().any(|&(low, high)| (low..=high).contains(&u));
        let found = holds(unit) || (ignore_case && variants(unit).into_iter().any(holds));
        found != self.negated
    }
}

const DIGITS: &[(u16, u16)] = &[(0x30, 0x39)];
const WORD: &[(u16, u16)] = &[(0x30, 0x39), (0x41, 0x5A), (0x5F, 0x5F), (0x61, 0x7A)];
const SPACE: &[(u16, u16)] = &[(0x09, 0x0D), (0x20, 0x20)];

/// All units outside sorted `ranges`.
fn complement(ranges: &[(u16, u16)]) -> Vec<(u16, u16)> {
    let mut out = Vec::new();
    let mut next = 0u32;
    for &(low, high) in ranges {
        if u32::from(low) > next {
            out.push((next as u16, low - 1));
        }
        next = u32::from(high) + 1;
    }
    if next <= 0xFFFF {
        out.push((next as u16, 0xFFFF));
    }
    out
}

/// The set `\d`, `\W`, … names.
fn escape_set(letter: u16) -> Option<Vec<(u16, u16)>> {
    Some(match char::from(u8::try_from(letter).ok()?) {
        'd' => DIGITS.to_vec(),
        'w' => WORD.to_vec(),
        's' => SPACE.to_vec(),
        'D' => complement(DIGITS),
        'W' => complement(WORD),
        'S' => complement(SPACE),
        _ => return None,
    })
}

fn single(mut chars: impl Iterator<Item = char>) -> Option<u16> {
    let first = chars.next()?;
    if chars.next().is_some() {
        return None;
    }
    u16::try_from(u32::from(first)).ok()
}

/// The unit that stands for all cases of a letter. Windows pairs a capital
/// with its small letter only when each is the other's; so not the Kelvin
/// sign with `k`, nor final sigma with sigma. Its tables are older than the
/// Georgian and Cherokee capitals.
fn fold(unit: u16) -> u16 {
    if unit < 0x80 {
        return if (0x41..=0x5A).contains(&unit) { unit + 32 } else { unit };
    }
    if matches!(unit, 0x10A0..=0x10FF | 0x13A0..=0x13FF | 0x1C80..=0x1CBF | 0xAB70..=0xABBF) {
        return unit;
    }
    let Some(c) = char::from_u32(u32::from(unit)) else { return unit };
    let Some(lower) = single(c.to_lowercase()).filter(|&l| l != unit) else { return unit };
    // The letters with a capital, a title and a small form (`Ǆ ǅ ǆ`).
    if matches!(unit, 0x1C5 | 0x1C8 | 0x1CB | 0x1F2) {
        return lower;
    }
    let back = char::from_u32(u32::from(lower)).and_then(|l| single(l.to_uppercase()));
    if back == Some(unit) { lower } else { unit }
}

/// The other cases of a letter.
fn variants(unit: u16) -> [u16; 3] {
    let lower = fold(unit);
    let upper = char::from_u32(u32::from(lower)).and_then(|l| single(l.to_uppercase()));
    let upper = upper.filter(|&u| fold(u) == lower).unwrap_or(unit);
    let title = if matches!(upper, 0x1C4 | 0x1C7 | 0x1CA | 0x1F1) { upper + 1 } else { unit };
    [lower, upper, title]
}

#[derive(Debug, Clone)]
enum Node {
    Unit(u16),
    /// `.`
    Any,
    Set(Set),
    /// `\c` without a letter: matches nothing.
    Never,
    Start,
    End,
    WordBoundary(bool),
    Group(usize, Box<Node>),
    BackReference(usize),
    Look { ahead: Box<Node>, negative: bool },
    Sequence(Vec<Node>),
    Choice(Vec<Node>),
    Repeat { node: Box<Node>, min: u32, max: u32, greedy: bool },
}

struct Parser<'p> {
    pattern: &'p [u16],
    at: usize,
    groups: usize,
    depth: usize,
}

fn unit(c: char) -> u16 {
    c as u16
}

impl Parser<'_> {
    fn peek(&self) -> Option<char> {
        self.pattern.get(self.at).map(|&u| char::from_u32(u32::from(u)).unwrap_or('\u{FFFD}'))
    }

    fn eat(&mut self, c: char) -> bool {
        let found = self.pattern.get(self.at) == Some(&unit(c));
        self.at += usize::from(found);
        found
    }

    fn choice(&mut self) -> VbaResult<Node> {
        let mut options = vec![self.sequence()?];
        while self.eat('|') {
            options.push(self.sequence()?);
        }
        Ok(if options.len() == 1 { options.remove(0) } else { Node::Choice(options) })
    }

    fn sequence(&mut self) -> VbaResult<Node> {
        let mut nodes = Vec::new();
        while let Some(c) = self.peek().filter(|c| !matches!(c, '|' | ')')) {
            if matches!(c, '*' | '+' | '?') || self.counts().is_some() {
                return Err(VbaError::new(NOTHING_TO_REPEAT));
            }
            let node = self.atom()?;
            nodes.push(self.repeated(node)?);
        }
        Ok(if nodes.len() == 1 { nodes.remove(0) } else { Node::Sequence(nodes) })
    }

    /// `{2}`, `{2,}` or `{2,5}` here: its numbers and length. Anything else in
    /// braces is ordinary text.
    fn counts(&self) -> Option<(u32, u32, usize)> {
        let rest = self.pattern.get(self.at..)?;
        if rest.first() != Some(&unit('{')) {
            return None;
        }
        let number = |from: usize| -> (Option<u32>, usize) {
            let digits = rest[from..].iter().take_while(|u| (0x30..=0x39).contains(*u));
            let (mut value, mut length) = (None, 0);
            for &d in digits {
                value = Some(value.unwrap_or(0u32).saturating_mul(10).saturating_add(u32::from(d) - 0x30));
                length += 1;
            }
            (value, from + length)
        };
        let (min, mut at) = number(1);
        let min = min?;
        let mut max = min;
        if rest.get(at) == Some(&unit(',')) {
            let (upper, end) = number(at + 1);
            max = upper.unwrap_or(u32::MAX);
            at = end;
        }
        (rest.get(at) == Some(&unit('}'))).then_some((min, max, at + 1))
    }

    fn repeated(&mut self, node: Node) -> VbaResult<Node> {
        let (min, max) = if self.eat('*') {
            (0, u32::MAX)
        } else if self.eat('+') {
            (1, u32::MAX)
        } else if self.eat('?') {
            (0, 1)
        } else if let Some((min, max, length)) = self.counts() {
            self.at += length;
            (min, max)
        } else {
            return Ok(node);
        };
        if matches!(node, Node::Start | Node::End | Node::WordBoundary(_)) {
            return Err(VbaError::new(NOTHING_TO_REPEAT));
        }
        if min > max {
            return Err(VbaError::new(SYNTAX));
        }
        let greedy = !self.eat('?');
        if matches!(node, Node::Look { .. }) && min > 1 {
            // `(?=a){2}` never matches in VBScript.
            return Ok(Node::Never);
        }
        Ok(Node::Repeat { node: Box::new(node), min, max, greedy })
    }

    fn atom(&mut self) -> VbaResult<Node> {
        let c = self.pattern[self.at];
        self.at += 1;
        Ok(match char::from_u32(u32::from(c)).unwrap_or('\u{FFFD}') {
            '.' => Node::Any,
            '^' => Node::Start,
            '$' => Node::End,
            '[' => Node::Set(self.class()?),
            '(' => self.group()?,
            '\\' => self.escape()?,
            _ => Node::Unit(c),
        })
    }

    fn group(&mut self) -> VbaResult<Node> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return Err(VbaError::new(OUT_OF_STACK));
        }
        let mut number = None;
        let mut look = None;
        if self.eat('?') {
            match self.peek() {
                Some(':') => {}
                Some('=') => look = Some(false),
                Some('!') => look = Some(true),
                _ => return Err(VbaError::new(SYNTAX)),
            }
            self.at += 1;
        } else {
            self.groups += 1;
            number = Some(self.groups);
        }
        let inner = self.choice()?;
        if !self.eat(')') {
            return Err(VbaError::new(UNCLOSED_GROUP));
        }
        self.depth -= 1;
        Ok(match (number, look) {
            (Some(number), _) => Node::Group(number, Box::new(inner)),
            (None, Some(negative)) => Node::Look { ahead: Box::new(inner), negative },
            // One element, so that a repeat covers all of it.
            (None, None) => Node::Sequence(vec![inner]),
        })
    }

    /// `n` hex digits here.
    fn hex(&mut self, n: usize) -> Option<u16> {
        let digits = self.pattern.get(self.at..self.at + n)?;
        let mut value = 0;
        for &d in digits {
            value = value * 16 + char::from_u32(u32::from(d))?.to_digit(16)?;
        }
        self.at += n;
        u16::try_from(value).ok()
    }

    /// `\101`: up to three octal digits, at most `\377`.
    fn octal(&mut self) -> Option<u16> {
        let mut value = None;
        for _ in 0..3 {
            let Some(digit) = self.peek().and_then(|c| c.to_digit(8)) else { break };
            let next = value.unwrap_or(0) * 8 + digit as u16;
            if next > 0o377 {
                break;
            }
            value = Some(next);
            self.at += 1;
        }
        value
    }

    /// The unit an escape names (after the `\`), in a class or outside one;
    /// None for `\c` without a letter.
    fn escaped_unit(&mut self) -> VbaResult<Option<u16>> {
        if let Some(value) = self.octal() {
            return Ok(Some(value));
        }
        let Some(&c) = self.pattern.get(self.at) else { return Err(VbaError::new(SYNTAX)) };
        self.at += 1;
        Ok(Some(match char::from_u32(u32::from(c)).unwrap_or('\u{FFFD}') {
            't' => 9,
            'n' => 10,
            'v' => 11,
            'f' => 12,
            'r' => 13,
            'x' => self.hex(2).unwrap_or(c),
            'u' => self.hex(4).unwrap_or(c),
            'c' => match self.peek().filter(char::is_ascii_alphabetic) {
                Some(letter) => {
                    self.at += 1;
                    unit(letter) % 32
                }
                None => return Ok(None),
            },
            _ => c,
        }))
    }

    fn escape(&mut self) -> VbaResult<Node> {
        let Some(&c) = self.pattern.get(self.at) else { return Err(VbaError::new(SYNTAX)) };
        if let Some(ranges) = escape_set(c) {
            self.at += 1;
            return Ok(Node::Set(Set { ranges, negated: false }));
        }
        if c == unit('b') || c == unit('B') {
            self.at += 1;
            return Ok(Node::WordBoundary(c == unit('b')));
        }
        // A group opened already, by the longest number there is one for.
        let digit = |at: usize| {
            self.pattern.get(at).filter(|u| (0x30..=0x39).contains(*u)).map(|&u| usize::from(u - 0x30))
        };
        if let Some(first) = digit(self.at).filter(|&d| d > 0) {
            if let Some(two) = digit(self.at + 1).map(|d| first * 10 + d).filter(|&n| n <= self.groups) {
                self.at += 2;
                return Ok(Node::BackReference(two));
            }
            if first <= self.groups {
                self.at += 1;
                return Ok(Node::BackReference(first));
            }
        }
        Ok(self.escaped_unit()?.map_or(Node::Never, Node::Unit))
    }

    /// `[…]`, after the `[`.
    fn class(&mut self) -> VbaResult<Set> {
        let mut set = Set { ranges: Vec::new(), negated: self.eat('^') };
        let mut first = true;
        loop {
            // A `]` straight after the `[` is itself.
            if !first && self.eat(']') {
                return Ok(set);
            }
            first = false;
            let Some(low) = self.class_item(&mut set)? else { continue };
            // `a-z`; a `-` before the `]` is itself.
            let range = self.pattern.get(self.at) == Some(&unit('-'))
                && self.pattern.get(self.at + 1).is_some_and(|&u| u != unit(']'));
            if !range {
                set.ranges.push((low, low));
                continue;
            }
            self.at += 1;
            let before = set.ranges.len();
            let high = self.class_item(&mut set)?;
            match high {
                Some(high) if high >= low => set.ranges.push((low, high)),
                // `z-a`, `a-\d`.
                _ => {
                    set.ranges.truncate(before);
                    return Err(VbaError::new(BAD_RANGE));
                }
            }
        }
    }

    /// One unit of a class; None when it was a set (`\d`), added to `set`.
    fn class_item(&mut self, set: &mut Set) -> VbaResult<Option<u16>> {
        let Some(&c) = self.pattern.get(self.at) else { return Err(VbaError::new(UNCLOSED_CLASS)) };
        self.at += 1;
        if c != unit('\\') {
            return Ok(Some(c));
        }
        let Some(&letter) = self.pattern.get(self.at) else { return Err(VbaError::new(SYNTAX)) };
        if let Some(ranges) = escape_set(letter) {
            self.at += 1;
            set.ranges.extend(ranges);
            // `\d-x`: the `-` is itself.
            if self.eat('-') {
                set.ranges.push((unit('-'), unit('-')));
            }
            return Ok(None);
        }
        if letter == unit('b') {
            self.at += 1;
            return Ok(Some(8));
        }
        self.escaped_unit()
    }
}

#[derive(Debug, Clone)]
enum Step {
    /// One unit.
    One(One),
    Never,
    Start,
    End,
    WordBoundary(bool),
    BackReference(usize),
    /// Remember the position (a group's start is slot 2n, its end 2n + 1).
    Save(usize),
    Jump(usize),
    /// Go on, and come back to the other place if that fails.
    Try { first: usize, second: usize },
    /// A repeat of one unit, `min` to `max` times.
    Run { one: One, min: usize, max: usize, greedy: bool },
    /// Start counting a repeat in register `r`.
    Reset(usize),
    /// Repeat again, or leave to `exit`.
    Loop { r: usize, min: u32, max: u32, greedy: bool, exit: usize },
    /// Count one more repeat and note where it starts.
    Enter(usize),
    /// The end of a repeat: back to its [`Step::Loop`], or out after an empty one.
    Again { r: usize, min: u32, top: usize, exit: usize },
    /// A lookahead, whose steps follow up to `after`.
    Look { negative: bool, after: usize },
    /// The end of the pattern or a lookahead.
    Done,
}

#[derive(Debug, Clone)]
enum One {
    Unit(u16),
    Any,
    Set(Set),
}

/// A compiled pattern.
#[derive(Debug, Clone)]
pub struct Program {
    steps: Vec<Step>,
    pub groups: usize,
    registers: usize,
    ignore_case: bool,
    multi_line: bool,
}

/// Where the pattern and each group matched: start and end by unit.
pub type Captures = Vec<Option<(usize, usize)>>;

fn compile(node: &Node, steps: &mut Vec<Step>, registers: &mut usize, ignore_case: bool) {
    let one = |node: &Node| match node {
        Node::Unit(u) => Some(One::Unit(if ignore_case { fold(*u) } else { *u })),
        Node::Any => Some(One::Any),
        Node::Set(set) => Some(One::Set(set.clone())),
        _ => None,
    };
    if let Some(one) = one(node) {
        steps.push(Step::One(one));
        return;
    }
    match node {
        Node::Unit(_) | Node::Any | Node::Set(_) => {}
        Node::Never => steps.push(Step::Never),
        Node::Start => steps.push(Step::Start),
        Node::End => steps.push(Step::End),
        Node::WordBoundary(at) => steps.push(Step::WordBoundary(*at)),
        Node::BackReference(n) => steps.push(Step::BackReference(*n)),
        Node::Group(n, inner) => {
            steps.push(Step::Save(2 * n));
            compile(inner, steps, registers, ignore_case);
            steps.push(Step::Save(2 * n + 1));
        }
        Node::Sequence(nodes) => nodes.iter().for_each(|n| compile(n, steps, registers, ignore_case)),
        Node::Choice(options) => {
            let mut ends = Vec::new();
            for (i, option) in options.iter().enumerate() {
                let last = i + 1 == options.len();
                let at = steps.len();
                if !last {
                    steps.push(Step::Never);
                }
                compile(option, steps, registers, ignore_case);
                if !last {
                    ends.push(steps.len());
                    steps.push(Step::Never);
                    steps[at] = Step::Try { first: at + 1, second: steps.len() };
                }
            }
            let end = steps.len();
            for at in ends {
                steps[at] = Step::Jump(end);
            }
        }
        Node::Look { ahead, negative } => {
            let at = steps.len();
            steps.push(Step::Never);
            compile(ahead, steps, registers, ignore_case);
            steps.push(Step::Done);
            steps[at] = Step::Look { negative: *negative, after: steps.len() };
        }
        Node::Repeat { node, min, max, greedy } => {
            if let Some(one) = one(node) {
                steps.push(Step::Run { one, min: *min as usize, max: *max as usize, greedy: *greedy });
                return;
            }
            let r = *registers;
            *registers += 2;
            steps.push(Step::Reset(r));
            let top = steps.len();
            steps.push(Step::Never);
            steps.push(Step::Enter(r));
            compile(node, steps, registers, ignore_case);
            let exit = steps.len() + 1;
            steps.push(Step::Again { r, min: *min, top, exit });
            steps[top] = Step::Loop { r, min: *min, max: *max, greedy: *greedy, exit };
        }
    }
}

/// Something to undo or try when a path fails.
enum Back {
    /// Go on from this step and position.
    Path(usize, usize),
    /// A run of one unit that may end anywhere from `low` to `high`.
    Shorter { step: usize, low: usize, high: usize },
    Longer { step: usize, at: usize, end: usize },
    /// The memory slot's earlier value.
    Slot(usize, usize),
}

const UNSET: usize = usize::MAX;

struct Matcher<'t> {
    program: &'t Program,
    text: &'t [u16],
    /// The groups' positions, then the repeats' registers.
    memory: Vec<usize>,
    back: Vec<Back>,
    steps: u64,
}

fn is_word(u: Option<&u16>) -> bool {
    u.is_some_and(|u| WORD.iter().any(|(low, high)| (low..=high).contains(&u)))
}

fn is_break(u: Option<&u16>) -> bool {
    matches!(u, Some(10 | 13))
}

impl Matcher<'_> {
    fn one(&self, one: &One, at: usize) -> bool {
        let Some(&u) = self.text.get(at) else { return false };
        match one {
            One::Unit(wanted) => u == *wanted || (self.program.ignore_case && fold(u) == *wanted),
            One::Any => u != 10,
            One::Set(set) => set.contains(u, self.program.ignore_case),
        }
    }

    fn remember(&mut self, slot: usize, value: usize) {
        self.back.push(Back::Slot(slot, self.memory[slot]));
        self.memory[slot] = value;
    }

    /// The next path to try, back to `floor`; None when there is none.
    fn retreat(&mut self, floor: usize) -> Option<(usize, usize)> {
        while self.back.len() > floor {
            match self.back.pop()? {
                Back::Path(step, at) => return Some((step, at)),
                Back::Slot(slot, value) => self.memory[slot] = value,
                Back::Shorter { step, low, high } => {
                    if high > low {
                        self.back.push(Back::Shorter { step, low, high: high - 1 });
                    }
                    return Some((step, high));
                }
                Back::Longer { step, at, end } => {
                    if let Some(Step::Run { one, .. }) = self.program.steps.get(step - 1) {
                        if at < end && self.one(one, at) {
                            self.back.push(Back::Longer { step, at: at + 1, end });
                            return Some((step, at + 1));
                        }
                    }
                }
            }
        }
        None
    }

    /// Runs from `step` at `at` to a [`Step::Done`]: where it ends.
    fn run(&mut self, mut step: usize, mut at: usize) -> VbaResult<Option<usize>> {
        let program = self.program;
        let floor = self.back.len();
        let slots = 2 * (program.groups + 1);
        loop {
            self.steps += 1;
            if self.steps > MAX_STEPS || self.back.len() > MAX_STACK {
                return Err(VbaError::new(OUT_OF_STACK));
            }
            let ok = match &program.steps[step] {
                Step::Done => return Ok(Some(at)),
                Step::Never => false,
                Step::One(one) => {
                    let found = self.one(one, at);
                    at += 1;
                    found
                }
                Step::Start => at == 0 || (program.multi_line && is_break(self.text.get(at - 1))),
                Step::End => at == self.text.len() || (program.multi_line && is_break(self.text.get(at))),
                Step::WordBoundary(wanted) => {
                    let before = is_word(at.checked_sub(1).and_then(|i| self.text.get(i)));
                    (before != is_word(self.text.get(at))) == *wanted
                }
                Step::BackReference(n) => {
                    let (start, end) = (self.memory[2 * n], self.memory[2 * n + 1]);
                    // A group that holds nothing yet matches nothing, anywhere.
                    if start != UNSET && end != UNSET && end >= start {
                        let length = end - start;
                        let same = self.text.get(at..at + length).is_some_and(|here| {
                            let group = &self.text[start..end];
                            here == group
                                || (program.ignore_case && here.iter().zip(group).all(|(a, b)| fold(*a) == fold(*b)))
                        });
                        at += length;
                        same
                    } else {
                        true
                    }
                }
                Step::Save(slot) => {
                    self.remember(*slot, at);
                    true
                }
                Step::Jump(to) => {
                    step = *to;
                    continue;
                }
                Step::Try { first, second } => {
                    self.back.push(Back::Path(*second, at));
                    step = *first;
                    continue;
                }
                Step::Run { one, min, max, greedy } => {
                    let limit = self.text.len().min(at.saturating_add(*max));
                    let least = at.saturating_add(*min);
                    let goal = if *greedy { limit } else { least };
                    let mut end = at;
                    while end < goal && self.one(one, end) {
                        end += 1;
                    }
                    self.steps += (end - at) as u64 / 8;
                    if end < least {
                        false
                    } else {
                        if *greedy && end > least {
                            self.back.push(Back::Shorter { step: step + 1, low: least, high: end - 1 });
                        } else if !*greedy && end < limit {
                            self.back.push(Back::Longer { step: step + 1, at: end, end: limit });
                        }
                        at = end;
                        true
                    }
                }
                Step::Reset(r) => {
                    self.remember(slots + r, 0);
                    self.remember(slots + r + 1, UNSET);
                    true
                }
                Step::Loop { r, min, max, greedy, exit } => {
                    let count = self.memory[slots + r];
                    if count < *min as usize {
                        true
                    } else if count >= *max as usize {
                        step = *exit;
                        continue;
                    } else if *greedy {
                        self.back.push(Back::Path(*exit, at));
                        true
                    } else {
                        self.back.push(Back::Path(step + 1, at));
                        step = *exit;
                        continue;
                    }
                }
                Step::Enter(r) => {
                    self.remember(slots + r, self.memory[slots + r] + 1);
                    self.remember(slots + r + 1, at);
                    true
                }
                Step::Again { r, min, top, exit } => {
                    // An empty repeat is kept, but not made again.
                    let empty = self.memory[slots + r + 1] == at;
                    let enough = self.memory[slots + r] >= *min as usize;
                    step = if empty && enough { *exit } else { *top };
                    continue;
                }
                Step::Look { negative, after } => {
                    let base = self.back.len();
                    let found = self.run(step + 1, at)?.is_some();
                    if found && !negative {
                        // Its groups stay; its other paths don't.
                        let kept = self.back.split_off(base);
                        self.back.extend(kept.into_iter().filter(|b| matches!(b, Back::Slot(..))));
                    } else {
                        while self.back.len() > base {
                            if let Some(Back::Slot(slot, value)) = self.back.pop() {
                                self.memory[slot] = value;
                            }
                        }
                    }
                    if found != *negative {
                        step = *after;
                        continue;
                    }
                    false
                }
            };
            if ok {
                step += 1;
            } else {
                match self.retreat(floor) {
                    Some((s, a)) => (step, at) = (s, a),
                    None => return Ok(None),
                }
            }
        }
    }
}

impl Program {
    /// Compiles a pattern: errors 5017 to 5021 for one VBScript refuses.
    pub fn new(pattern: &[u16], ignore_case: bool, multi_line: bool) -> VbaResult<Program> {
        let mut parser = Parser { pattern, at: 0, groups: 0, depth: 0 };
        let node = parser.choice()?;
        if parser.at < pattern.len() {
            // A `)` that closes nothing.
            return Err(VbaError::new(SYNTAX));
        }
        let (mut steps, mut registers) = (Vec::new(), 0);
        compile(&node, &mut steps, &mut registers, ignore_case);
        steps.push(Step::Done);
        Ok(Program { steps, groups: parser.groups, registers, ignore_case, multi_line })
    }

    /// The first match at or after `from`.
    pub fn find(&self, text: &[u16], from: usize) -> VbaResult<Option<Captures>> {
        let slots = 2 * (self.groups + 1);
        let mut matcher =
            Matcher { program: self, text, memory: vec![UNSET; slots + self.registers], back: Vec::new(), steps: 0 };
        for start in from..=text.len() {
            if let Some(end) = matcher.run(0, start)? {
                let mut captures = vec![Some((start, end))];
                captures.extend((1..=self.groups).map(|n| {
                    let (start, end) = (matcher.memory[2 * n], matcher.memory[2 * n + 1]);
                    (start != UNSET && end != UNSET && start <= end).then_some((start, end))
                }));
                return Ok(Some(captures));
            }
            matcher.back.clear();
        }
        Ok(None)
    }

    /// Every match (`all`), or the first.
    pub fn matches(&self, text: &[u16], all: bool) -> VbaResult<Vec<Captures>> {
        let mut out = Vec::new();
        let mut from = 0;
        while let Some(captures) = if from <= text.len() { self.find(text, from)? } else { None } {
            if let Some(Some((start, end))) = captures.first() {
                from = if end > start { *end } else { end + 1 };
            }
            out.push(captures);
            if !all {
                break;
            }
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn units(text: &str) -> Vec<u16> {
        text.encode_utf16().collect()
    }

    fn first(pattern: &str, text: &str) -> Result<Option<(usize, usize)>, i32> {
        let found = Program::new(&units(pattern), false, false).and_then(|p| p.find(&units(text), 0));
        found.map(|m| m.and_then(|m| m[0])).map_err(|e| e.number)
    }

    #[test]
    fn a_pattern_that_would_take_forever_is_an_error() {
        assert_eq!(first("(a+)+$", &format!("{}b", "a".repeat(60))), Err(OUT_OF_STACK));
    }

    #[test]
    fn long_texts_need_no_stack_of_their_own() {
        let text = "ab".repeat(200_000);
        assert_eq!(first("^(?:ab)*$", &text), Ok(Some((0, 400_000))));
        assert_eq!(first("^(a|b)*?$", &text), Ok(Some((0, 400_000))));
        assert_eq!(first(&"(".repeat(5000), "a"), Err(OUT_OF_STACK));
    }

    #[test]
    fn one_unit_runs_give_back_what_the_rest_needs() {
        assert_eq!(first("a.*c", "xabcbcb"), Ok(Some((1, 6))));
        assert_eq!(first("a.*?c", "xabcbcb"), Ok(Some((1, 4))));
        assert_eq!(first("a{2,3}?b", "aaaab"), Ok(Some((1, 5))));
        assert_eq!(first(r"\d{3,}", "12 1234"), Ok(Some((3, 7))));
    }
}
