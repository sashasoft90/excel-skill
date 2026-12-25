//! What to do when Excel answers that it is busy.
//!
//! While a dialog is open, a cell is being edited or Excel is still starting, it refuses
//! every call without carrying it out. So the same call can simply be made again, and
//! mostly works a moment later.

use std::fmt;
use std::time::Duration;

/// How long to try again before giving up.
pub const PATIENCE: Duration = Duration::from_secs(30);
/// Once Excel has been given up on, closing it should not take as long again.
pub const LAST_PATIENCE: Duration = Duration::from_secs(3);

const FIRST_PAUSE: Duration = Duration::from_millis(100);
const LONGEST_PAUSE: Duration = Duration::from_secs(1);

const CALL_REJECTED: u32 = 0x8001_0001;
const RETRY_LATER: u32 = 0x8001_010A;
/// VBA_E_IGNORE: the object model is suspended, mostly by a cell being edited.
const IGNORED: u32 = 0x800A_C472;

/// Excel stayed busy until patience ran out.
#[derive(Debug)]
pub struct ExcelBusy {
    code: u32,
    waited: Duration,
}

impl fmt::Display for ExcelBusy {
    fn fmt(&self, formatter: &mut fmt::Formatter) -> fmt::Result {
        write!(
            formatter,
            "Excel is busy and refused the call for {} seconds (0x{:08X}). Most often a \
             dialog is open in Excel, a cell is being edited, or Excel is still starting or \
             loading add-ins. Finish that in Excel, then run the command again.",
            self.waited.as_secs(),
            self.code
        )
    }
}

impl std::error::Error for ExcelBusy {}

/// Makes the call again until it is not refused any more.
pub fn retry<T, E>(
    patience: Duration,
    mut sleep: impl FnMut(Duration),
    code: impl Fn(&E) -> u32,
    mut call: impl FnMut() -> Result<T, E>,
) -> Result<Result<T, E>, ExcelBusy> {
    let mut waited = Duration::ZERO;
    let mut pause = FIRST_PAUSE;
    loop {
        let outcome = call();
        let code = match &outcome {
            Err(error) => code(error),
            Ok(_) => return Ok(outcome),
        };
        if !matches!(code, CALL_REJECTED | RETRY_LATER | IGNORED) {
            return Ok(outcome);
        }
        if waited >= patience {
            return Err(ExcelBusy { code, waited });
        }
        sleep(pause);
        waited += pause;
        pause = (pause * 2).min(LONGEST_PAUSE);
    }
}

#[cfg(test)]
mod tests {
    use std::time::Duration;

    use super::{LAST_PATIENCE, PATIENCE, retry};

    fn run(patience: Duration, answers: &[Result<i32, u32>]) -> (String, usize, Duration) {
        let mut calls = 0;
        let mut slept = Duration::ZERO;
        let outcome = retry(
            patience,
            |pause| slept += pause,
            |code| *code,
            || {
                calls += 1;
                answers[(calls - 1).min(answers.len() - 1)]
            },
        );
        let text = match outcome {
            Ok(result) => format!("{result:?}"),
            Err(error) => error.to_string(),
        };
        (text, calls, slept)
    }

    #[test]
    fn a_refused_call_is_made_again() {
        let answers = [Err(0x8001_0001), Err(0x8001_010A), Err(0x800A_C472), Ok(7)];
        let (outcome, calls, slept) = run(PATIENCE, &answers);
        assert_eq!((outcome.as_str(), calls), ("Ok(7)", 4));
        assert_eq!(slept, Duration::from_millis(700));
    }

    #[test]
    fn another_error_is_returned_at_once() {
        let (outcome, calls, slept) = run(PATIENCE, &[Err(0x8002_0009)]);
        assert_eq!((outcome, calls), (format!("Err({})", 0x8002_0009u32), 1));
        assert_eq!(slept, Duration::ZERO);
    }

    #[test]
    fn patience_ends_with_the_real_cause() {
        let (outcome, _, slept) = run(PATIENCE, &[Err(0x8001_0001)]);
        assert!(outcome.contains("Excel is busy"), "{outcome}");
        assert!(outcome.contains("0x80010001"), "{outcome}");
        assert!(!outcome.contains("Trust"), "{outcome}");
        assert!(slept >= PATIENCE && slept < PATIENCE + Duration::from_secs(1));
        assert!(run(LAST_PATIENCE, &[Err(0x8001_0001)]).2 < Duration::from_secs(4));
    }
}
