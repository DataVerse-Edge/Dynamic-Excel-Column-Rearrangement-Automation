# Dynamic-Excel-Column-Rearrangement-Automation
Problem Statement

Data exported from a source system can arrive with columns in a
different or disrupted sequence from the sequence required by a
downstream tool.

In a manual process, users must identify the required columns, rearrange
them into the correct order, verify the structure, and then prepare the
file for upload or copy/paste into the target tool. When this activity
is repeated across multiple modules or worksheets, it becomes
time-consuming and increases the risk of manual sequencing errors.

This project demonstrates a generic Excel VBA solution for solving that
problem.

Business Problem

A weekly or recurring data file contains information for multiple
units/modules. The source data has the correct information, but the
column order is not guaranteed to match the required target structure.

The manual workflow is:

Source Data → Identify Columns → Manually Rearrange → Verify → Prepare Target File

The goal is to replace this with:

Source Data → Select Modules → Read Configured Sequence → Automatically Rearrange → Validate → Target-Ready Output

Key Requirements

The solution should:

Import a source workbook containing multiple worksheets/modules.

Allow the user to specify which modules/sheets should be processed.

Rearrange columns dynamically based on a configurable desired
sequence.

Avoid hard-coding physical column positions.

Allow the desired sequence to be changed without modifying the VBA
code.

Process multiple worksheets in the same execution.

Exclude source/reference fields that are not required in the final
target output.

Generate a clean, target-ready output.

Provide basic processing/validation information through a log.

Example

The dummy source data intentionally contains this disrupted sequence:

Description → WorkOrder → DIA_Status → Plant → MaterialType → Quantity → Module → MaterialCode → UOM → RequiredDate

The configured target sequence is:

MaterialCode → Description → MaterialType → Quantity → UOM → WorkOrder → Module → Plant → RequiredDate

The automation dynamically identifies the columns by their names and
rearranges them into the configured sequence.

Why Dynamic Mapping?

A position-based macro could fail if the source system changes the
location of a column.

For example:

Today MaterialCode may be Column H.

In a future export it may become Column C.

The automation should still locate MaterialCode by its header and
place it in the configured target position.

This makes the solution more reusable and maintainable.

Dummy Data

The repository includes three generic unit/module sheets:

Unit_A

Unit_B

Unit_C

It also includes a Config sheet containing the desired column
sequence.

All data is fictional and contains no company, customer, credential, or
production information.

Expected Outcome

The final output should contain the same business information as the
source while:

Following the configured column sequence.

Removing the unnecessary DIA_Status field from the final
target-ready output.

Supporting multiple modules.

Requiring no manual column rearrangement.

Remaining configurable when the target sequence changes.

Before vs After

Before

Source → Manual column identification → Manual rearrangement → Verification → Target tool

After

Source → Dynamic header mapping → Automatic rearrangement → Validation → Target tool

Portfolio Value

This project demonstrates practical skills in:

Excel VBA

Dynamic column mapping

Data transformation

Multi-sheet workbook processing

Process automation

Configuration-driven design

Validation and logging

Problem solving

Reducing repetitive manual work
