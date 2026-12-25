//! The messages converted code shows with `MsgBox`.
//!
//! There is nobody to show them to, so a calculation gives them with its
//! results: [`give`] runs it, and [`collect`] gives the text of each message, in the
//! order they were shown. A calculation that fails gives them with its error,
//! as VBA often shows one just before.

use std::cell::RefCell;
use std::error::Error;
use std::future::Future;
use std::pin::Pin;
use std::task::{Context, Poll};

use codcel_calculation_engine::excel_error::with_messages;

use crate::convert::{c_lng, c_str};
use crate::error::VbaResult;
use crate::variant::Variant;

type AnyError = Box<dyn Error + Send + Sync>;

thread_local! {
    /// The messages of the calculations being polled on this thread, the innermost last.
    static SHOWN: RefCell<Vec<Vec<String>>> = const { RefCell::new(Vec::new()) };
}

/// `MsgBox prompt, buttons, title`, its answer not used. Outside a [`collect`]
/// the message goes nowhere.
pub fn show(prompt: &Variant, buttons: Option<&Variant>, title: Option<&Variant>) -> VbaResult<()> {
    let text = c_str(&prompt.default_value())?.to_string();
    if let Some(buttons) = buttons {
        c_lng(&buttons.default_value())?;
    }
    if let Some(title) = title {
        c_str(&title.default_value())?;
    }
    SHOWN.with(|shown| {
        if let Some(messages) = shown.borrow_mut().last_mut() {
            messages.push(text);
        }
    });
    Ok(())
}

/// How many messages the current calculation has shown.
pub(crate) fn count() -> usize {
    SHOWN.with(|shown| shown.borrow().last().map_or(0, Vec::len))
}

/// Takes back the messages after the first `count`: the function that showed
/// them runs again.
pub(crate) fn take_back(count: usize) {
    SHOWN.with(|shown| {
        if let Some(messages) = shown.borrow_mut().last_mut() {
            messages.truncate(count);
        }
    });
}

/// Runs a calculation, and gives its result and the messages it showed. Only
/// those shown while it is polled count, so calculations that take turns on
/// one thread don't mix theirs.
pub fn collect<F: Future>(calculation: F) -> Collect<F> {
    Collect { calculation: Box::pin(calculation), messages: Vec::new() }
}

/// [`collect`] for code that doesn't wait: what `f` gives, and the messages it shows.
pub(crate) fn gather<T>(f: impl FnOnce() -> T) -> (T, Vec<String>) {
    let mut f = Some(f);
    let mut calculation = collect(std::future::poll_fn(move |_| match f.take() {
        Some(f) => Poll::Ready(f()),
        None => Poll::Pending,
    }));
    loop {
        if let Poll::Ready(done) = Pin::new(&mut calculation).poll(&mut Context::from_waker(std::task::Waker::noop())) {
            return done;
        }
    }
}

/// See [`collect`].
pub struct Collect<F> {
    calculation: Pin<Box<F>>,
    messages: Vec<String>,
}

impl<F: Future> Future for Collect<F> {
    type Output = (F::Output, Vec<String>);

    fn poll(mut self: Pin<&mut Self>, context: &mut Context<'_>) -> Poll<Self::Output> {
        /// Ends the collecting, by a panic too.
        struct Shown;
        impl Shown {
            fn take(&self) -> Vec<String> {
                SHOWN.with(|shown| shown.borrow_mut().last_mut().map(std::mem::take).unwrap_or_default())
            }
        }
        impl Drop for Shown {
            fn drop(&mut self) {
                SHOWN.with(|shown| shown.borrow_mut().pop());
            }
        }
        let so_far = std::mem::take(&mut self.messages);
        SHOWN.with(|shown| shown.borrow_mut().push(so_far));
        let shown = Shown;
        let polled = self.calculation.as_mut().poll(context);
        let messages = shown.take();
        match polled {
            Poll::Ready(result) => Poll::Ready((result, messages)),
            Poll::Pending => {
                self.messages = messages;
                Poll::Pending
            }
        }
    }
}

/// Runs a calculation that can show messages: `put` puts them in its result, and
/// an error carries them ([`codcel_calculation_engine::excel_error::error_messages`]).
pub async fn give<T>(
    calculation: impl Future<Output = Result<T, AnyError>>, put: impl FnOnce(&mut T, Vec<String>),
) -> Result<T, AnyError> {
    let (result, messages) = collect(calculation).await;
    match result {
        Ok(mut output) => {
            put(&mut output, messages);
            Ok(output)
        }
        Err(error) => Err(with_messages(error, messages)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use codcel_calculation_engine::excel_error::error_messages;
    use std::task::Waker;

    /// Waits once, so that another calculation gets its turn.
    struct Turn(bool);
    impl Future for Turn {
        type Output = ();
        fn poll(mut self: Pin<&mut Self>, _: &mut Context<'_>) -> Poll<()> {
            if std::mem::replace(&mut self.0, true) { Poll::Ready(()) } else { Poll::Pending }
        }
    }

    #[test]
    fn calculations_taking_turns_keep_their_own_messages() {
        let calculation = |name: &'static str| async move {
            show(&Variant::from(name), None, None).unwrap();
            Turn(false).await;
            show(&Variant::Long(2), Some(&Variant::Long(64)), Some(&Variant::from("Title"))).unwrap();
            name
        };
        let mut context = Context::from_waker(Waker::noop());
        let (mut a, mut b) = (Box::pin(collect(calculation("a"))), Box::pin(collect(calculation("b"))));
        assert!(a.as_mut().poll(&mut context).is_pending());
        assert!(b.as_mut().poll(&mut context).is_pending());
        let Poll::Ready(first) = a.as_mut().poll(&mut context) else { panic!("not ready") };
        let Poll::Ready(second) = b.as_mut().poll(&mut context) else { panic!("not ready") };
        assert_eq!(first, ("a", vec!["a".to_string(), "2".to_string()]));
        assert_eq!(second, ("b", vec!["b".to_string(), "2".to_string()]));
    }

    #[test]
    fn a_result_or_an_error_gets_the_messages() {
        let run = |fails: bool| {
            let calculation = async move {
                show(&Variant::from("Look"), None, None)?;
                if fails { Err("#N/A (Excel error)".into()) } else { Ok(Vec::new()) }
            };
            let mut calculation = Box::pin(give(calculation, |output: &mut Vec<String>, messages| *output = messages));
            match calculation.as_mut().poll(&mut Context::from_waker(Waker::noop())) {
                Poll::Ready(result) => result,
                Poll::Pending => panic!("not ready"),
            }
        };
        assert_eq!(run(false).unwrap(), ["Look"]);
        let error = run(true).unwrap_err();
        assert_eq!((error.to_string().as_str(), error_messages(error.as_ref())), ("#N/A (Excel error)", &["Look".to_string()][..]));
    }

    #[test]
    fn a_message_needs_text_and_a_number_of_buttons() {
        assert_eq!(show(&Variant::Null, None, None).unwrap_err().number, 94);
        assert_eq!(show(&Variant::from("a"), Some(&Variant::from("Title")), None).unwrap_err().number, 13);
    }
}
