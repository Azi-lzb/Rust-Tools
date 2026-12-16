//! Rust implementation package for the Python statistics tools.
//!
//! Workbook access must use the workspace's shared `excel-*` and
//! `ooxml-patch` crates. This package contains no Audit-specific types or flows.

pub mod archive_ops;
pub mod aspose_conversion;
pub mod aspose_documents;
pub mod aspose_edit;
pub mod aspose_integration;
pub mod aspose_post;
pub mod batch_ops;
pub mod batch_rename;
pub(crate) mod betteroffice_edit;
pub mod bo_calc;
pub mod bo_calc_batch;
pub mod config;
pub mod config_admin;
pub mod conversion;
pub mod conversion_engine;
mod independent_xls;
pub mod date_parse;
pub mod dedup_ops;
pub mod edit_plan;
pub mod engine_diag;
pub mod engine_reference;
pub mod excel_core_diag;
pub mod excel_edit_router;
pub mod excel_open_repair_batch;
pub mod file_commit;
pub mod file_rename_rules;
pub mod file_sort_prefix;
pub mod fx_header;
pub mod inplace_edit;
pub mod institution_normalize;
pub mod rea_overwrite;
pub mod rea_workbook;
pub mod local_filename_map;
pub mod ooxml_cell_styles;
pub mod path_map;
pub mod print_ops;
pub mod quick;
pub mod region_sum;
pub mod result_validation;
pub mod review_output;
pub mod rule_engine;
pub mod run_logging;
mod diagnostic_report;
pub mod sheet_extract;
pub mod sheet_rename;
pub mod source_discovery;
pub mod static_print_engines;
pub mod submission_check;
pub mod summary_ops;
pub mod timeline_extract;
pub mod timeline_ops;
pub mod workbook_extract;
pub mod xls_simple_recalc;
