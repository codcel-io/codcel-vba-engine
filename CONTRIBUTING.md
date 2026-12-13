# Contributing to Codcel VBA Engine

Thank you for your interest in contributing to the Codcel VBA Engine.

This repository contains the Rust runtime that VBA functions converted by Codcel call: `Variant` and its subtypes, VBA's operators, conversions and comparisons, VBA's built-in functions, `WorksheetFunction`, `Range` and the other objects, and VBA run-time errors.

We welcome contributions that improve correctness, compatibility, performance, maintainability, and documentation.

---

## Scope of This Repository

This repository is intended for work related to the VBA runtime, including:

- `Variant` behaviour: subtypes, type promotion, overflow, Empty and Null
- Operators, conversions (`CInt`, `CDate`, …) and comparisons, including `Like` and `Option Compare`
- VBA built-in functions such as `Format`, `Round`, `DateAdd` and `Split`
- `WorksheetFunction` and `Application` members
- `Range`, `Worksheet`, `Scripting.Dictionary` and `Collection`
- VBA run-time errors and their numbers
- Locale handling of numbers and dates in text
- Tests and compatibility validation
- Developer documentation for the engine

This repository does not read or convert VBA source; Codcel does that. If your issue is about how VBA was converted, or about the Codcel product itself rather than this specific Rust engine repository, please use the Codcel contact channels:

- General contact: https://codcel.io/contact
- Product bug reports: https://codcel.io/contact/bugs
- Feature requests: https://codcel.io/contact/features

---

## Before You Start

Before opening a Pull Request, please:

- Check whether a similar issue or pull request already exists
- Keep the change focused and limited in scope
- Prefer behaviour that matches VBA in Excel as closely as practical
- Add or update tests for any behaviour change
- Avoid unrelated formatting-only changes in the same PR

---

## Reporting Bugs

If you find a bug in this repository, please open a GitHub issue.

A good bug report includes:

- The VBA function, operator or object involved (e.g. `Format`, `CDate`, `+` on a `Variant`)
- The VBA code and input values used
- The actual result
- The expected result
- Whether the expected result was verified in Excel's VBA, with the Excel version and regional settings
- A minimal reproducible example
- Any relevant logs, panic messages, or failing test output

Examples of useful issue titles:

- `Round(2.5) returns 3 instead of 2`
- `CDate("1/2/2024") reads the day and month the wrong way round in en-GB`
- `Integer + Integer does not raise overflow error 6`

If the problem is in the Codcel application rather than this Rust engine, report it via:

- https://codcel.io/contact/bugs
- bugs@codcel.io

---

## Suggesting Enhancements

Enhancements are welcome.

Examples include:

- Support for more VBA built-in functions or `WorksheetFunction` members
- Better compatibility with VBA edge cases
- Performance improvements
- Refactoring that improves readability or maintainability
- Improved test coverage
- Developer tooling improvements

For broader product ideas, language targets, or commercial feature requests, please use:

- https://codcel.io/contact/features
- features@codcel.io

---

## Contribution Workflow

All changes must come through Pull Requests.

Direct commits to protected branches should not be used except by repository owners when absolutely necessary.

Typical workflow:

1. Fork the repository
2. Create a branch for your change
3. Make your changes
4. Add or update tests
5. Run the test suite
6. Open a Pull Request

Example branch names:

- `fix-round-currency`
- `add-strconv`
- `refactor-variant-compare`

---

## Pull Request Guidelines

Please keep Pull Requests focused and clearly explained.

Each Pull Request should ideally include:

- A short summary of the change
- The reason for the change
- The VBA behaviour being matched or improved, as Excel runs it
- Notes on any edge cases
- Tests added or updated
- Any compatibility considerations

Please avoid mixing multiple unrelated changes into a single PR.

---

## VBA Compatibility Expectations

This project aims to match VBA as Excel runs it as closely as practical.

When contributing runtime logic:

- Prefer verified VBA behaviour over assumptions or documentation alone
- Document any known deviations from Excel
- Be careful with type promotion, overflow and the `Variant` subtype of a result
- Consider Empty, Null, Missing and error values
- Consider the workbook's and the caller's locale
- Preserve backward compatibility where practical unless a bug fix requires otherwise

Where possible, include:

- Example Excel inputs and outputs
- Boundary cases
- Invalid input cases
- Cross-checks against known Excel results

---

## Local Development Across Repositories

This crate depends on `codcel-calculation-engine` by published version, not by git. To
build against your local checkouts instead of the crates.io releases, add a
`[patch.crates-io]` section to your `~/.cargo/config.toml`:

```toml
[patch.crates-io]
codcel-calculation-engine = { path = "/path/to/codcel-calculation-engine" }
```

This applies to every cargo invocation on your machine, so unreleased changes in one
engine are picked up by the others without a publish. Remove or comment it out before
verifying that a change works against the published crates.

---

## Tests

Tests are required for behaviour changes.

Please add or update tests when you:

- Fix a bug
- Add a VBA function, operator or object
- Change conversion, comparison or arithmetic behaviour
- Refactor logic that could affect results

Where useful, tests should include:

- Standard cases
- Edge cases
- Invalid argument cases
- Results verified in Excel's VBA
- Regression tests for previous bugs

Unit tests live next to the code in `src/`. The tests in `tests/` replay Excel's saved
results from `tests/excel/`, snapshots of a corpus of VBA test workbooks built and
calculated in Excel. The snapshots are generated, so please don't edit them. If your
change needs a new Excel case, describe it in the PR and a maintainer will add it to the
corpus.

Before submitting a PR, run:

```bash
cargo test
cargo clippy --all-targets --all-features -- -D warnings
```

---

## Coding Style

Please follow normal Rust best practices:

- Keep functions focused
- Prefer clear naming over cleverness
- Avoid unnecessary allocations where possible
- Keep public behaviour stable unless intentionally changing it
- Add comments where Excel behaviour is surprising or non-obvious
- Prefer small, reviewable refactors

This repository is formatted by hand. Please match the style of the surrounding code, and don't run `cargo fmt`: it would rewrite every file.

---

## Documentation

If your change affects public behaviour, update relevant documentation as appropriate.

Examples:

- Supported VBA functions and objects
- Behaviour notes
- Known limitations
- Examples
- Compatibility notes

If the change is primarily documentation-related, consider whether it belongs in `codcel-docs` instead of this repository.

---

## Confidentiality and Example Files

Do not submit confidential spreadsheets, customer models, or regulated data.

If a data example is needed:

- Use anonymized or synthetic data
- Reduce the example to the smallest reproducible case
- Remove sensitive business information

---

## Review and Merge Process

All Pull Requests are reviewed by a maintainer.

Maintainers may request changes for:

- correctness
- Excel compatibility
- test coverage
- code clarity
- repository scope

A Pull Request may be rejected if it:

- lacks tests for behavioural changes
- changes unrelated areas unnecessarily
- introduces unclear behaviour differences from Excel
- belongs in another repository

---

## Licensing

This project is dual licensed under the MIT License ([LICENSE-MIT](LICENSE-MIT)) and the
Apache License, Version 2.0 ([LICENSE-APACHE](LICENSE-APACHE)), at the user's option.

Unless you explicitly state otherwise, any contribution you intentionally submit for
inclusion in this repository, as defined in the Apache-2.0 license, shall be dual
licensed as above, without any additional terms or conditions.

### Developer Certificate of Origin

Contributions must be signed off under the [Developer Certificate of Origin](https://developercertificate.org). Signing off certifies that you wrote the
contribution, or otherwise have the right to submit it under the licenses above.

Add the sign-off by committing with `-s`:

```bash
git commit -s -m "Raise error 6 when an Integer sum overflows"
```

This appends a trailer to your commit message:

```
Signed-off-by: Your Name <your.email@example.com>
```

The name and email must match those on the commit. Pull requests whose commits are not
signed off cannot be merged.

---

## Thank You

We appreciate contributions that help improve VBA compatibility, correctness, and developer experience in the Codcel VBA Engine.
