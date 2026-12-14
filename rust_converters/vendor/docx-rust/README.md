# Local patch for docx-rust 0.1.10

This directory contains `src/`, `LICENSE` and `Cargo.toml.orig` (renamed to
`Cargo.toml`) from [docx-rust 0.1.10](https://crates.io/crates/docx-rust/0.1.10).
The SHA-256 of the original crate is
`75463cd42bd579fdf76cf10ff1c4fb5988568c726f8ed4c2ed3921ddb6ef5c89`.

The published 0.1.10 and 0.1.11 releases require zip 1 and 4 respectively.
Both ranges are affected by [GHSA-m665-v7pm-7grj](https://github.com/advisories/GHSA-m665-v7pm-7grj)
and [GHSA-8hxf-qr8p-62x4](https://github.com/advisories/GHSA-8hxf-qr8p-62x4).

The local manifest disables publishing and uses zip 9.0.5 or later in the
9.x series with DEFLATE support. In `src/docx.rs`, the synchronous reader
checks ZIP header consistency before reading any part and collects the
fallible entry names once, propagating decoding errors.

Return to a registry dependency when upstream supports a patched zip release
and checks header consistency. From `rust_converters/`, verify with
`cargo tree --locked -i zip` and `cargo test --locked --test docx_archive`.
