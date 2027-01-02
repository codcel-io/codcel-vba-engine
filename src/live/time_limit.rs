//! How long a macro may run: one that never ends would keep its thread, and the macros that wait for it.

use super::moves::failed;
use super::LiveWorkbook;
use crate::error::{VbaError, VbaResult, ENDED};
use std::cell::Cell;
use std::time::{Duration, Instant};

#[derive(Clone, Copy)]
struct Clock {
    limit: Duration,
    /// None until the macro starts.
    ends: Option<Instant>,
    /// Whether the macro was told to stop.
    is_late: bool,
}

thread_local! {
    static CLOCK: Cell<Option<Clock>> = const { Cell::new(None) };
}

impl LiveWorkbook {
    /// How long a macro may run on this workbook; None for as long as it takes. What it changed before it
    /// is stopped is kept.
    pub fn limit_time(&self, limit: Option<Duration>) {
        self.state().time_limit = limit;
    }
}

/// Runs `macro_` with the limit, which ends with it: the outputs are calculated without one. With the
/// error that stopped the macro, when its time was up.
pub(super) fn within<T>(limit: Option<Duration>, macro_: impl FnOnce() -> T) -> (T, Option<VbaError>) {
    /// Puts back the clock there was, by a panic too.
    struct Back(Option<Clock>);
    impl Drop for Back {
        fn drop(&mut self) {
            CLOCK.set(self.0);
        }
    }
    let _back = Back(CLOCK.replace(limit.map(|limit| Clock { limit, ends: None, is_late: false })));
    let result = macro_();
    let late = CLOCK.get().filter(|clock| clock.is_late).map(|clock| {
        failed(&format!("The macro was stopped because it ran for longer than {} seconds, the time it was given", clock.limit.as_secs_f64()))
    });
    (result, late)
}

/// The macro starts now.
pub(crate) fn start_clock() {
    if let Some(clock @ Clock { ends: None, .. }) = CLOCK.get() {
        // A limit past the last time there is, is none.
        CLOCK.set(Instant::now().checked_add(clock.limit).map(|ends| Clock { ends: Some(ends), ..clock }));
    }
}

/// Converted macros ask this at each turn of a loop, each step of a procedure with error handling and each
/// call. When the time is up it is an error that no `On Error` catches, also in a function that a formula
/// cell calls: there the cell gets an error, and the macro stops when it asks next.
pub fn check_time() -> VbaResult<()> {
    match CLOCK.get() {
        Some(clock @ Clock { ends: Some(ends), .. }) if clock.is_late || Instant::now() >= ends => {
            CLOCK.set(Some(Clock { is_late: true, ..clock }));
            Err(VbaError::new(ENDED))
        }
        _ => Ok(()),
    }
}
