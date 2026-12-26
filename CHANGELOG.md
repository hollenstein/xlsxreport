# Changelog

## [Unreleased]

### Added
- The exceptions `XlsxReportError` and `TemplateError` (a `ValueError`) and the warning `TemplateWarning` (a `UserWarning`) in `xlsxreport.exceptions`.
- `xlsxreport.check_template` returns all errors and warnings of a template file or mapping as `TemplateIssue`s (with an `IssueLevel`; both classes are in `xlsxreport.validate`). `print()` shows an issue as readable text. `xlsxreport validate` uses this one check. Each issue names the parameter it concerns, and unknown section parameters get a suggestion for the name they may have meant.
- `xlsxreport validate` finds duplicate keys in a template file, for example two sections with the same name, and reports them as errors.
- `xlsxreport validate --strict` also exits with 1 on warnings.
- `TableTemplate.from_yaml` creates a template from the text of a YAML template and checks it like `TableTemplate.load`.
- Compiling a table emits a `TemplateWarning` when a section has an empty header or the same header for several of its columns, for example after `remove_tag`. The same header in different sections, such as `P-value` in each comparison group, is not reported.
- Compiling a table emits a `TemplateWarning` when a section with `log2: true` has columns with negative values, which are empty in the report. The values are then probably already log-transformed. Zeros give no warning.
- Compiling a table emits a `TemplateWarning` when a section applies a conditional format, such as a color scale, to a column in which all values are text, for example because of decimal commas or an entry such as `n.d.`. The conditional format has no effect there. In a standard section, only `column_conditional_format` gives this warning, because these sections often mix names and numbers.
- Compiling a table emits a `UserWarning` when the table has an index that is not written to the report: a named index, a `MultiIndex` or an index of values that are not integers. Call `table.reset_index()` to keep it.
- `xlsxreport templates` commands: `templates list` lists the templates that can be used by name and whether they are bundled or in the user template directory (the application data directory), noting when a user template overrides a bundled one; `--json` prints them as JSON. `templates add FILE` validates a `.yaml` or `.yml` template and copies it into the user template directory, replacing an existing file only with `--overwrite`. `templates dir` prints the user template directory, and with `--reveal` creates it if it does not exist and opens it.
- `xlsxreport init` writes a new `template.yaml` file (or `-o/--outfile`) from the bundled starter template, with default settings (except that `write_supheader` is `true`), common formats, and commented-out examples of all four section types. With `--from TEMPLATE`, it copies an existing template by name or file path instead, keeping its comments and line endings. Existing files are replaced only with `--overwrite`.
- `xlsxreport inspect TABLE` shows the number of rows and the name, data type and number of missing values of each column of a table, without showing the values of the table. With `--json`, it prints them as JSON.
- `xlsxreport validate TEMPLATE --table TABLE` also shows how the template fits a table: the columns that each section writes with their headers, the template columns that the table doesn't have (with similar column names as suggestions, and for each comparison of a comparison section), the sections without columns and the reason, and the table columns that no section uses. The last lines name all missing template columns with their sections and the similar column names, the sections without columns, and the first unused table columns. The text is the same as `print(match_columns(table, template))`, followed by a hint at `--json` if the list of unused table columns is shortened. Only the column names of the table are read. A template that matches no column gives a warning, except a template without sections that has `append_remaining_columns: true`. A single section without columns gives none.
- `xlsxreport validate --json` prints the errors and warnings of the template, and the match with the table, as JSON.
- `xlsxreport compile --nrows N` compiles a quick preview from the first `N` rows. Without `-o`, the preview is written to `<name>.preview.xlsx` instead of `<name>.report.xlsx`.
- `xlsxreport compile` prints a short summary after writing the report: the number of rows, matched sections, matched columns, missing template columns, and table columns that no section uses, which are appended as hidden columns or not written. It also names the missing template columns with their sections and similar column names of the table, and the sections without columns.
- `xlsxreport compile --json` prints the path and the number of rows of the report, the match with the table as in `xlsxreport validate --table TABLE --json`, and all warnings, as JSON. The warnings are also printed to stderr.
- `xlsxreport compile --require-all` writes no report and exits with 1 if a column or label of the template is not in the table, or if a section matches no column. The error lists everything that is missing. Columns that an earlier section already writes count as found. A missing sample is only found if the template lists it in `labels`. `xlsxreport validate --table TABLE --require-all` checks the same without writing a report.
- `xlsxreport reference [PARAMETER]` shows the settings and section parameters that a template can have, with their types, defaults and descriptions. It also describes the common properties of `formats` and `conditional_formats` with their allowed values and an example, the special format names `header` and `supheader`, and the supported types of conditional formats, such as `data_bar`. With `--json`, it prints them as JSON. `xlsxreport.template_reference()` returns the same as a list of `TemplateParameter`s (in `xlsxreport.reference`), and `print()` shows each of them as in the command.
- `xlsxreport --version` prints the installed version.
- `python -m xlsxreport` runs the command line interface.
- `TemplateSection` can be edited like a dictionary: `del`, `pop`, `setdefault`, `update`, `keys`, `len` and iteration work. Each change is checked, and an invalid change raises a `TemplateError` and leaves the section unchanged. `update` checks all its changes together, so one call can change the kind of a section and set parameters that only the new kind allows.
- `TableTemplate.copy()` and `TemplateSection.copy()` return a copy that is independent of the original.
- `template.sections.duplicate(name, new_name, to=None, **changes)` adds a copy of a section under a new name, by default at the end, and sets the given parameters in the copy, for example `template.sections.duplicate("Intensity", "LFQ", tag="LFQ intensity")`.
- `xlsxreport.write_report(table, template, path, tab_name="Report")` writes a single formatted Excel tab without a table of contents from a `TableTemplate`. To use a template file or a template name, load it with `TableTemplate.load(get_template_path(...))`. It returns the same match as `xlsxreport.match_columns`, which shows the template columns that the table doesn't have. If no section of the template matches a column of the table, it raises a `TemplateError` and writes no file; a template without sections is only accepted with `append_remaining_columns: true`. `ReportBuilder` only warns in this case. `xlsxreport compile` now uses it too.
- `xlsxreport.match_columns(table, template)` returns how a template matches a table, without writing a report: the kind and the tag of each section, the columns that it writes with their headers and supheaders, the template columns and labels that the table doesn't have (with similar column names as suggestions, and for each comparison of a comparison section), the columns that an earlier section already writes, the keys of `column_format`, `column_conditional_format` and `column_width` in tag and label tag sections that match no column, and the table columns that no section uses. `match.is_complete` is `True` if no template column or label is missing and every section has a column in the table; each `SectionMatch` has `is_complete` too. `match.section(name)` returns the match of one section, and `print(match)` shows everything as text, as does a notebook. The classes of the result (`TableMatch`, `SectionMatch`, `MatchedColumn`, `UnmatchedColumn`, `TakenColumn` and `UnusedKey`) are in `xlsxreport.compiler`.
- `xlsxreport.list_templates()` returns the templates that can be used by name as a list of `TemplateFile`s (in `xlsxreport.appdir`), like `xlsxreport templates list`.
- The public API is defined by `__all__` of `xlsxreport` and of its public modules `exceptions`, `template`, `validate`, `compiler`, `appdir` and `reference`. All other names are internal and can change in any release. `xlsxreport.template` now also exports `TableTemplateSections`, `TableTemplateSettings`, `TableTemplateFormats` and `TableTemplateConditionalFormats`.
- `check_template` also accepts a `TableTemplate`, for example to check it after editing it in code.
- `TemplateError.issues` holds the errors that the message lists as `TemplateIssue`s.
- `repr` of a `TableTemplate` shows the settings that are set.
- The section parameter `hidden` groups and hides the columns of a section in the Excel sheet. Adjacent hidden sections form one group with one expand button. The parameter `hide_section`, which older versions used for this, is still not allowed, but its error now points to `hidden`.
- The section parameter `min_section_width` sets a minimum total width of a section in pixels. The columns of a narrower section are widened in proportion to their widths, for example so that a long supheader fits. In a comparison section, it applies to each comparison group.
- The section parameter `column_width` sets the widths of individual columns in pixels, for example `column_width: {"Protein name": 200}`, and overrides `width`. In a comparison section, its keys are the entries of `columns`, as for `column_format`.

### Changed
- xlsxreport requires xlsxwriter 3.2.5 or newer, up from 3.1.2. Older versions accept invalid color names and write a wrong color, and 3.2.4 cannot be imported.
- The warnings about undefined format names and about no matching template section are now `TemplateWarning`s. They are still `UserWarning`s, so existing warning filters keep working. A template without sections no longer gives the warning if it has `append_remaining_columns: true`.
- `xlsxreport validate` exits with 1 when the template has errors, for example a YAML syntax error. Before, it exited with 0. Scripts that check the exit code should be reviewed.
- `xlsxreport validate` no longer reports the expected main sections as missing, nor the formats and settings that are not used or not given. These notes were informational and made valid templates look wrong.
- `TableTemplate`, `TableTemplate.from_dict` and `TableTemplate.load` check templates in the same way as `xlsxreport validate`. They raise one `TemplateError` that lists every error with the parameter it concerns, instead of a `ValueError` with a generic message. `TemplateError` is a `ValueError`, so existing `except ValueError` clauses keep working. `TableTemplate.load` reads the file once.
- Breaking: a template file with a key that is defined twice, for example two sections with the same name, no longer loads. Before, the last value silently replaced the others. A tag section with a `tag` that is not a valid regular expression also no longer loads; before, it loaded but every report with it failed.
- Loading or creating a `TableTemplate` emits a `TemplateWarning` for unknown top-level keys (such as `groups` and `args` from before 0.1.0), unknown settings, unknown format properties, values that a format property does not have, and unsupported conditional format types without a nested `format` (which are now ignored when writing the report). Before, these were ignored silently or passed to xlsxwriter. Format names that are used but not defined are still only reported when a table is compiled.
- The template check warns about options without effect: a `supheader` when the setting `write_supheader` is not set (set it to `false` to leave the supheaders out without a warning), a `supheader` in a comparison section, and a key of `column_format`, `column_conditional_format` or `column_width` that is not in the `columns` of a standard or comparison section. The first one is given by `xlsxreport validate` and when a table is compiled, not when a `TableTemplate` is created. `xlsxreport validate --strict` exits with 1 for these warnings.
- Warnings about undefined format names show the full path, for example `sections.Scores.column_format.Q-value`, and suggest a similar name. Errors for invalid YAML name the usual causes and show the line, shortened if it is long, before the message of the YAML parser, and say that the rest of the template was not checked. A pandas `Index` or numpy array for `columns` or `labels` is still an error, which now points to `list(...)`.
- Breaking: format and conditional format descriptions (including `header_format` and `supheader_format`) are now tested by writing them to an in-memory workbook and closing it. Errors from xlsxwriter (such as `border: thin`, invalid colors in newer xlsxwriter versions, or list/mapping values), conditional format rules with a nested `format`, and invalid `min_type`, `mid_type` or `max_type` values are now `TemplateError`s. Unknown or unsupported conditional format types stay `TemplateWarning`s, reusing xlsxwriter's warning text. An unknown format property is a `TemplateWarning` that names the property and suggests a similar one, for example `Unknown property 'colr'. Did you mean 'color'?`. A value that a property does not have, such as `valign: center`, or a text like `"no"` for `bold`, is a `TemplateWarning` too.
- Breaking: `template.sections.add`, `insert` and item assignment store a copy of a `TemplateSection` that is passed to them. Before, the template and the caller shared the section, so changing one changed the other, also when the same section was added to two templates.
- Breaking: `TemplateSection` and `template.sections.add`, `insert` and item assignment raise a `TemplateError` that names the invalid parameters (and the section), instead of a generic `ValueError`, or a `TypeError` when the parameters were not a dictionary.
- Breaking: two `TemplateSection`s with the same parameters are now equal, and a `TemplateSection` is also equal to a dictionary with its parameters. A `TemplateSection` can therefore no longer be used in a set or as a dictionary key.
- Breaking: `copy()` of a template's `formats` and `conditional_formats` also copies the format descriptions. Before, the copy and the original shared them.
- Breaking: assigning an unknown setting or an invalid value, for example `template.settings["colum_width"] = 45`, raises a `TemplateError` that suggests the setting that may have been meant. Before, the assignment was accepted and an unknown setting had no effect. An unknown setting in a template file is still only a warning.
- Breaking: assigning to `template.formats` or `template.conditional_formats` raises a `TemplateError` when the name is not text, the description is not a mapping, or xlsxwriter rejects the description, and emits a `TemplateWarning` for unknown format properties, values that a property does not have, or unsupported conditional format types without a nested `format`. Before, any assignment was accepted.
- Breaking: a template stores a copy of the format descriptions it is given, by the constructor and by assignment. Before, changing a description that was passed to a template also changed the template.
- Breaking: a negative index in `template.sections.insert` is the position that the new section has afterwards, as in `reposition`, so `-1` makes it the last section. Before, `-1` inserted it before the last section.
- Breaking: `template.sections[key]` raises a `TypeError` when `key` is neither a name nor an index, for example `1.5` or `True`. Before, it returned `None` for `1.5` and the second section for `True`.
- Breaking: all methods of `template.sections` that select a section raise a `KeyError` that suggests a similar name when the name does not exist, and an `IndexError` when the index is out of range. Before, an index that is out of range and an invalid name in `insert`, `duplicate` and `reposition` raised a `ValueError`.
- Breaking: section names that are not text are rejected with a `TemplateError` by `add`, `insert`, `duplicate` and `update` of `template.sections`.
- Breaking: assigning to `template.sections`, `template.formats`, `template.conditional_formats` or `template.settings` checks the new value like the constructor of `TableTemplate` and stores a copy of it. Before, a dictionary was stored without a check, and writing the report failed later with an internal error.
- Reading a setting that does not exist raises a `KeyError` that suggests a similar name.
- Breaking: compiling a table checks the whole template first and raises a `TemplateError` that lists all its errors, for example after `template.sections["Intensity"]["labels"].append(1)`. Before, such a change inside a nested value made compiling fail later with another error, or wrote a wrong report.
- The template check reports errors for invalid `header_format` and `supheader_format` descriptions and a `TemplateWarning` for unknown properties, also in `xlsxreport validate`. The warning about an invalid format while a report is written is now a `TemplateWarning` too.
- `xlsxreport compile` and `xlsxreport validate` exit with 2 instead of 1 when the template does not exist. The error suggests an available template with a similar name.
- `xlsxreport compile` exits with 1 and lists the errors of an invalid template, each with the parameter it concerns, instead of showing a traceback. The template is checked before the table is read.
- Breaking: `xlsxreport compile -o/--outfile` takes the path of the report file. A relative path is relative to the current directory; before, `-o` took a file name that was placed next to the input file. Without `-o`, the report is still written next to the input file.
- Breaking: `xlsxreport compile` reads an input file that ends in `.csv` with a comma as separator, unless `-s/--sep` is given. Before, every file was read with a tab by default.
- The CLI now uses Cyclopts instead of click. `--help` (and `-h`) uses Cyclopts' layout, and usage and command errors print `Error: <message>` on stderr.
- `xlsxreport` without a subcommand now prints help and exits with 0 instead of 2.
- `xlsxreport appdir` and `xlsxreport compile --outpath` are hidden from `--help`.
- Every `xlsxreport compile -o` that names a directory now exits with 2, including non-existent paths ending in `/` or `\`.
- `xlsxreport compile` exits with 2 instead of 1 when the output directory does not exist.
- `xlsxreport compile` exits with 1 and prints a readable message instead of a traceback for an unreadable table (such as an empty file or an Excel file), a template file that is not UTF-8 text, content Excel cannot hold, a report that is too large for an Excel file, or a locked or unwritable report file.
- `xlsxreport compile` prints the paths of the input, template and report files only after the template and the table have been checked. Before, it also announced a report file that it then refused to write.
- `xlsxreport compile` exits with 1 and writes no report when no section of the template matches a column of the table, for example because of a wrong separator, also with `append_remaining_columns: true`. Before, it wrote a report without the template's columns. A template without any sections is only accepted with `append_remaining_columns: true`.
- The CLI prints warnings as `Warning: <message>` on stderr, without the path and source line of the Python code.
- `get_template_path` and `ReportBuilder` also accept a `pathlib.Path`. `get_template_path` always returns a string.
- Breaking: `ReportBuilder.add_report_table` raises a `TypeError` immediately when the template is not a `TableTemplate`, for example a template name or swapped arguments. Before, the error came only when the report was built, and did not explain the problem.
- The CLI writes UTF-8 when its output goes to a pipe or a file. Before, it used the encoding of the system, for example cp1252 on Windows, and characters such as `µ` in column names could be read wrongly by other programs.
- On Windows, wildcards (`*`), `~` and `%VAR%` in CLI arguments are no longer expanded by the program.

### Fixes
- `write_report`, `match_columns`, `ReportBuilder.add_table` and `ReportBuilder.add_report_table` raise a `TypeError` immediately when `table` is not a pandas `DataFrame`.
- Breaking: `ReportBuilder.build` (and `write_report`) raises a `FileNotFoundError` before processing any tab when the output directory does not exist. Before, a missing directory raised `xlsxwriter.exceptions.FileCreateError` only when the file was written.
- Errors about the columns of a table name their origin. `log2` on columns that are not numeric names the section and the columns. Repeated column names are reported as a problem of the table or of the `columns` of a section, with the section.
- Warnings while a report is written name the report tab, as errors do.
- `get_template_path` says where it searched for a template that it can't find, and suggests an available template with a similar name. `TableTemplate.load` and `check_template` point to `get_template_path` when the missing file has the name of an available template. All three still raise a `FileNotFoundError`.
- Breaking: the section `unqiue_spectral_count` of the bundled template `fragpipe.yaml` is now named `unique_spectral_count`. Code that selects the section by its name has to use the new name. The report does not change.
- `ReportBuilder` emits a `UserWarning` when the report path does not end in `.xlsx`.
- When `ReportBuilder.close` fails with a `PermissionError` inside `xlsxwriter.exceptions.FileCreateError` (and the path is not a directory), it adds a note that the file may be open in Excel and that `close()` or `write_report()` can be called again.
- `ReportBuilder.add_toc` now uses `"Table of contents"` as the heading instead of `"Table of content"`, and the tab no longer lists itself in the table of contents.
- Breaking: `ReportBuilder.add_toc` no longer takes `tab_description`. It was the description in the row of the table of contents for itself, which no longer exists.
- `ReportBuilder.add_table` now writes every column, including columns with an empty name or a name starting with a line break. Before, its tag `^.` skipped them.
- `xlsxreport compile` and `xlsxreport inspect` keep a column of numbers as text if it has identifiers that a conversion would change: whole numbers with a leading zero (`007`), whole numbers with more than 15 digits, and digits, `E` or `e`, and digits (`2310009E13`) unless a value in the column has a decimal point or a signed exponent. Before, `007` was silently written as `7`, `1E5` as `100000`, and long numbers lost their last digits. In a large file, a column with numbers and text is now text in all rows. Before, some of its values could be written as numbers. `log2: true` fails for a column that is now text.
- `xlsxreport compile` writes the report, and all commands keep their exit code, when the program that reads their output closes the pipe early, for example `xlsxreport compile ... | head -1`. Before, `compile` stopped with a traceback and wrote no report.
- Comparison sections keep the columns of one comparison together when one entry of `columns` is part of another, such as `P-value` and `Adj. P-value`. Before, a table with the comparison in front and the longer entry first (`a vs b Adj. P-value`, `a vs b P-value`) got a wrong comparison `a vs b Adj`, and with `remove_tag` the adjusted p-values had the header `P-value`.
- `xlsxreport compile` exits with 1 when the rows of the table have more fields than the header, for example because of decimal commas in a `.csv` file or row names without a column name. Before, the values were silently written under the wrong headers and the first columns were lost. A single separator at the end of the rows is still accepted, and no longer shifts the values. `xlsxreport inspect` checks this too.
- `xlsxreport validate` exits with 1 and prints an error when the template file is not a text file with UTF-8 encoding, instead of showing a traceback.
- `check_template`, `TableTemplate.load` and all commands now report unreadable characters (such as control characters in a binary file) and invalid unquoted dates (such as `2026-02-30`) as template errors instead of raising a `ReaderError` or `ValueError`.
- Hidden columns now keep their width when expanded in Excel, and the collapsed flag moves to the column after the hidden group. Remaining columns added by `append_remaining_columns` now use the template's `column_width` setting instead of the default width.
- `update` and `|=` on `template.settings`, `template.formats` and `template.conditional_formats` check all entries first. If any entry is invalid, they raise one `TemplateError` that lists every error and leave the template unchanged. Before, the entries in front of the invalid one were already applied.
- `template.sections[0] = {...}` replaces the first section. Before, it added a section named `0`. `template.sections.get(0)` and `del template.sections[0]` accept an index too.
- `update` and `|=` on `template.sections` check all sections first and leave the template unchanged if one is invalid. Before, `|=` stored the sections without a check.
- `template.sections.insert` raises a `ValueError` when a section with the given name already exists, as `duplicate` does, and leaves the sections unchanged. Before, it either replaced the parameters of the existing section without moving it, or moved the existing section and ignored the new parameters, depending on the position.
- Label tag sections write all columns that match a label. Before, when several columns had the same label, for example `Intensity A` and `iBAQ A` with the tag `Intensity|iBAQ`, some columns could be left out or written in the wrong order, without a warning.
- `template.settings.get(name)` returns the default of a setting that is not set, as `template.settings[name]` does, instead of `None`. The representation of the settings now shows these defaults.
- Breaking: the options `tab_description`, `tab_color` and `add_to_toc` of `ReportBuilder.add_table`, `add_report_table`, `add_tab_writer` and `add_toc_writer` must be given by name. Before, `add_table` had them in another order than the other methods, so a color given by position could be ignored without a message.
- Breaking: `ReportBuilder` raises a `ValueError` when a tab is added after `build()` or `close()`, or when `build()` is called again after `close()`. Before, a tab added after `build()` was missing from the report without a message, and building again replaced the file. A second `close()` now says that the report has already been closed. If `close()` could not write the file, it can still be called again.
- `ReportBuilder` raises a `ValueError` as soon as a tab is added with an empty name or with a name that differs from another tab only in upper and lower case, which Excel does not distinguish. Before, the second case failed only when the report was built, and an empty name was replaced with a default name, so its link in the table of contents did not work.
- `xlsxreport compile` without `-o` now names the report `<name>.report.xlsx` when the input file has no extension, instead of `.report.xlsx`.
- `--reveal` in `compile`, `templates dir` and `appdir` now exits with 1 and prints an error naming the path when opening fails (on Windows and macOS, or when `xdg-open` is missing on Linux), instead of failing silently. `appdir --reveal` also exits with 1 and names the path when the app directory does not exist.
- CLI output containing characters that the output encoding cannot represent is now written with backslash escapes instead of raising a `UnicodeEncodeError`.

### Deprecated
- `xlsxreport appdir` prints a deprecation notice. Use the `xlsxreport templates` commands instead. Its `-t/--templates` option now shows its own help text instead of the one of `--reveal`.
- `xlsxreport compile --outpath` prints a deprecation notice and will be removed after 0.2.0. Use `-o/--outfile` instead, which now takes a path.

### Removed
- Breaking: the setting `evaluate_log2_transformation`, which guessed from the values whether they were already log2-transformed. A template with the value `true` no longer loads and raises a `TemplateError`, because ignoring it could transform values twice. Remove the setting, and in sections whose values are already log2, set `log2: false` and write the label into the `supheader`, for example `Intensity [log2]`. The value `false` still loads, but has no effect and gives a deprecation `TemplateWarning`, so `xlsxreport validate --strict` exits with 1. `template.settings["evaluate_log2_transformation"]` raises a `KeyError`.
- Breaking: the old validation API in `xlsxreport.validate` (`ErrorLevel`, `ValidationError`, `ValidationErrorType`, `MainSections` and the `validate_*` functions) and `xlsxreport.schemas.TEMPLATE_SCHEMA`. Use `xlsxreport.check_template` instead.
- Breaking: `prepare_compiled_sections` and `SectionWriter` can no longer be imported from `xlsxreport`, because they are internal. Use `xlsxreport.write_report` or `xlsxreport.ReportBuilder` to write a report.

## [0.1.2] - 2026-12-16

Correctness fixes; now requires Python 3.12 or higher

### Added
- The package now ships a `py.typed` marker, so type checkers use its type hints.
- Added project links (repository, documentation, changelog, issues) to the package metadata.

### Changed
- XlsxReport now requires Python 3.12 or higher.
- The package description now says that XlsxReport works with any tabular data, not only mass spectrometry results.
- Raised the minimum dependency versions to numpy 1.26.0, pandas 2.1.1 and pyyaml 6.0.1, the first releases that install on Python 3.12.
- `xlsxreport.__version__` is now read from the installed package metadata.

### Fixes
- Importing XlsxReport no longer raises a `SyntaxWarning` about an invalid escape sequence.
- Loading or validating a template file no longer leaves the file open.
- `ReportBuilder` no longer writes an incomplete Excel file when an exception is raised inside its `with` block.
- `ReportBuilder.close` now resets `ReportBuilder.workbook` to `None`.
- A table without rows is now written with its headers instead of as an empty sheet.
- Comparison sections now apply `column_format`, which they ignored before. `column_format` and `column_conditional_format` now apply to the columns of the comparison type that their key names exactly; before, `column_conditional_format` applied to every column whose name contained the key, so with the keys `Adjusted P-value` and `P-value`, in this order, both columns got the format of `P-value`.
- Sections with `border` now keep their left and right borders when `remove_duplicate_columns` removes their first or last column; the borders are added to the first and last column that remains.
- Compiling with `append_remaining_columns` no longer fails on templates without `formats` and no longer modifies `template.formats`.
- Compiling a table now emits a `UserWarning` for undefined format or conditional format names in any template section, and when no template section matches any column of the table.
- `get_template_path`, `xlsxreport compile`, and `xlsxreport validate` now fall back to the default templates bundled with the package when a template is not found at the given path or in the app directory, so bundled templates work without running `xlsxreport appdir --setup`.
- `xlsxreport compile --outpath` now accepts a path to a new file instead of requiring the file to already exist.
- Loading or validating a YAML template with syntax errors (such as an unclosed bracket) now reports the parser's error with line and column instead of raising `NotImplementedError`.
- The table of contents no longer leaves an empty row for each tab with `add_to_toc=False` before a listed tab, its bottom border now sits directly below the last entry, and it no longer fails when no tab is listed.
- Links in the table of contents to a tab whose name contains an apostrophe now open that tab.
- Tab descriptions in the table of contents are always written as text; a description starting with `=` no longer becomes a formula.
- An error raised while `ReportBuilder.build` writes a tab, or sets an invalid tab color, now names that tab in a note on the exception.
- Text in a table, its headers and supheaders is always written as text: a value starting with `=` no longer becomes a formula, and a value starting with `http://`, `https://`, `ftp://`, `mailto:` or `file://` is no longer turned into a link.
- A value that Excel can't hold no longer cuts the report silently. A string longer than the 32,767 characters of an Excel cell was truncated and the rest of its column was left empty; it now raises a `ValueError` that names the worksheet, the column and the cell. A value of an unsupported type, such as a list, raises a `TypeError` with the same details.
- A table with more rows or columns than an Excel worksheet holds now raises a `ValueError` before anything is written, instead of being cut off.
- `xlsxreport compile` no longer writes a report file when creating the report fails; an error now also names the tab.
- The numbers infinity and minus infinity are now written as the text `inf` and `-inf` instead of aborting the report. When a section's `log2` transformation is applied, values of zero or less, including `-inf`, are still written as blank cells.
- A table with column names that are not text, such as numbers after a transpose, now raises a `TypeError` that names them and the fix, instead of an error from a regular expression.
- A column with timezone-aware datetimes, which Excel can't store, now raises a `TypeError` that names the column and how to remove the timezone. Columns that the template doesn't select are not checked.

### Documentation
- Added a "How to cite" section and the Zenodo DOI to the README.md file.
- The documentation now explains that date columns need a template format with a date `num_format`, also for tables added with `ReportBuilder.add_table`; without it, Excel shows dates as plain numbers.

### Internal
- Manage the project with uv, with pinned dev tools in a dependency group and a committed lock file.
- Build the package with uv_build and move it to a `src/` layout.
- Replaced nox and the pytest workflow with a CI workflow that runs ruff, pyrefly and pytest on Linux, Windows and macOS.
- Formatted and linted the code with ruff and fixed the type errors reported by pyrefly.
- Split the tests into unit and integration tests, and made two tests independent of the xlsxwriter version.
- Pytest now turns warnings into errors.
- The integration tests compare written workbooks with golden workbooks through one shared helper, which also compares sheet names, cell types and the sheet layout (column widths, row heights, freeze panes, autofilter, merged cells, tab colors, hyperlinks) and names each difference. The script `scripts/regenerate_golden_files.py` regenerates the golden workbooks.
- The golden test writes a whole report with `ReportBuilder` (table of contents, two template tabs and an `add_table` tab) from a small synthetic table and two templates that use every section type. This test data replaces the MaxQuant table and template of the old golden test.
- Tests of the `compile`, `validate` and `appdir` commands, which redirect the app directory to a temporary folder.
- CI runs the tests against the built wheel instead of the source folder, so that files missing from the wheel fail the tests.
- A release workflow publishes a release when a version tag is pushed: it checks the tag against the project version and the changelog, runs the CI checks, builds and smoke-tests the package, publishes it to PyPI and creates a GitHub release with the newest changelog entry.

## [0.1.1] - 2024-09-21

Documentation and CI with GitHub Actions

### Internal
- Added GitHub Actions for automatic testing of the package.

### Documentation
- Updated the README.md file to provide more useful information about what XlsxReport is and the status of the project.
- Updated the DOCUMENTATION.md file with detailed information on how the table template works and which formatting options are available.
- Added an example output file from MaxQuant that can be used together with the "maxquant.yaml" template to create a formatted Excel report.

## [0.1.0] - 2024-04-23

Interface and template rewrite

This release introduces a new public interface for reading YAML template files, applying the template to a table (which now creates compiled table sections), and for writing compiled table sections to an Excel worksheet. In addition, with the `ReportBuilder` class a convenient high-level interface is introduced for creating (multi-tab) Excel reports from tables and table templates. Moreover, the YAML table templates have been partially redesigned, breaking backward compatibility.

### Added
- The `TableTemplate` class serves as the representation of a YAML template file in Python. It provides methods for both loading a YAML template file and saving to a YAML template file.
  - When creating a `TableTemplate` instance, the template is checked for type errors. If type errors are detected, a `ValueError` is raised.
  - Similarly, when loading a template from a YAML file, a non-parseable YAML file or the presence of type errors will raise a `ValueError`.
  - The `TableTemplateSections` class provides methods for adding, removing, and changing the order of sections from a template.
  - The `TableTemplate` class, and the classes for the four table template sections, provide a `__str__` method for viewing the content of the template.
- Added the `validate` module, which offers functions for validating YAML template file integrity, checking if data types in a template are correct, and confirming that the sections and parameters of a template are in accordance with the template specifications (which is refered to as the template schema).
- Add a new template section type called "**label tag section**". This section resembles the "tag section" but offers the ability to specify a list of additional labels for further column filtering after tag matching. It's primarily designed for in-code template creation or updating of existing sections, where the labels are known or extracted from the data.
  - The column order of the "label tag section" is determined by the order of the labels in the template.
- Introduced new functionality to the `xlsxreport` console script.
  - The command for generating a formatted Excel file is now `xlsxreport compile`.
    - Added an option to open the compiled Excel file using the `--reveal` flag.
  - The `xlsxreport appdir` command now reveals the location of the app directory.
    - Added an option to open the appdata directory in the file explorer using the `--reveal` flag.
    - Setting up the app directory can be accomplished with `xlsxreport appdir --setup` which creates the app directory and copies default report template files.
  - The `xlsxreport validate` command allows validating a YAML template file, with detected issues being printed to the console.
  - Added color highlighting to printed messages from command line scripts and improved printed message texts.

### Changed
- (!) Changed how the `xlsxreport` console scripts works. Now all scripts are called with `xlsxreport` plus a specific command.
- Renamed the Excel worksheet generated by the `xlsxreport compile` script from "Proteins"  to "Report".
- (!) Replaced the term "config" with "template" throughout the codebase.
- (!) Replaced the template keyword "groups" with "sections" in YAML template files.
- (!) Replaced the template keyword "args" with "settings" in YAML template files.
- (!) Replaced the term "report template" with "table template", which refers to the YAML template file as well as its Python representation the `TableTemplate` class.
- (!) Replaced the internally used term "TableSection" with "CompiledTableSection", to clearly distinguish between template and compiled table sections.
	- Renamed `writer.TableSectionWriter` to `writer.SectionWriter`.
	- Renamed `compiler.prepare_table_sections` to `compiler.prepare_compiled_sections`.
- (!) Replaced the "tag sample section" category with a simpler "tag section".
  - The "tag" parameter of the "tag section" is used as a regular expression pattern instead of simply looking for an exact match. This change allows for more flexible matching of columns and makes the additional selection of samples via a "sample_extraction_tag" obsolete.
- (!) Removed the `comparison_group` parameter from the **comparison section**, which is now identified by the simultaneous presence of the parameters "tag" and "columns".
- (!) Renamed the template section parameter "conditional" to "conditional_format".
- (!) Renamed the template section parameter "column_conditional" to "column_conditional_format".
- Changed the default value of the "evaluate_log2_transformation" setting to False.
- Changed the default value of the "write_supheader" setting to False.
- When no supheader name is specified the supheader cells are not merged and no format is applied .
- Changed the default format from `0` to the standard Excel format `General`.
- When attempting to use an invalid format for compiling an Excel report, the compiler will now apply no format and issue a warning instead of raising an exception. This change ensures consistent behavior for both conditional and standard cell formats. This change is also reflected in the validation module. When an invalid format description is identified, it now creates an error with an error level ERROR instead of CRITICAL, indicating that the template could still be utilized to create an Excel format despite the encountered issue.
- Updated the default templates "maxquant.yaml" and "fragpipe.yaml" to reflect the changes in the template schema and to improve the clarity of the generated Excel report.
- `appdir.get_template_path` raises `FileNotFoundError` instead of returning `None` when the specified template does not exist.

### Removed
- (!) Removed the `cassiopeia_report` command line script.
- (!) Removed the `xlsxreport_setup` script.
- (!) Removed `xlsxreport.writer.Datasheet` and `xlsxreport.writer.Reportbook`, which previously represented the public interface for creating a formatted Excel report.
- (!) Removed the default templates "msreport_lfq_protein.yaml" and  "cassiopeia.yaml".
- (!) Removed the "sample_extraction_tag" parameter from the table template settings.

### Internal
- Replaced the `appdirs` library with `platformdirs`, as `appdirs` is officially deprecated.

## [0.0.8] - 2023-11-22

Refactoring and new settings

### Changed
- `groups` in the yaml config file with the setting "border: True" will now always have
  a thick border line in the written Excel file (which is a border type 2 in Excel).
- NaN entries are now always written as an empty string to the Excel file.

### Added
- Added additional parameters to the settings (`args`) section of the yaml config file,
  which allow to control behaviors that were previously applied by default.
  - `write_supheader` (default: True), determines if a supheader row will be written.
  - `evaluate_log2_transformation` (default: True), if True values are evaluated before
    applying a log2 transformation to `groups` that have the "log2: True" setting.
  - `remove_duplicate_columns` (default: True), if True columns that were already used
    in a compiled `group` are removed from subsequent groups.
  - `add_autofilter` (default: True), if True adds an Excel auto filter to header row.
  - `freeze_cols` (default: 1), if larger than 0 applies freeze pane to the Excel file.
    The selected row for freezing will always be the header row, the selected column
    corresponds to the specified value.
- Added additional settings to `groups` in the yaml config file.
  - "hide_section: True" results in sections being hidden in the Excel file.
  - A "conditional" setting can now be added to "feature" groups, which allows applying
    a conditional format to all columns of the group. 

### Removed
- (!) Removed parameters `border_weight` and `nan_symbol` from the settings (`args`)
  section of the yaml config file.

### Internal
- Changed the build config file to `pyproject.toml`.
- Added extensive unit testing.
- Added an integration test for generating a formatted Excel file.

## [0.0.7] - 2023-10-11

Fix comparison group issue

### Fixes
  - Fixes a mix up of columns in comparison groups that was caused when an experiment 
    comparison was the exact substring of another, for example "exp1 vs exp2" and
    "exp3exp1 vs exp2".

## [0.0.6] - 2023-03-14

Fix missing supheader

### Fixes
  - Supheader not being written when a block contains only one column.

## [0.0.5] - 2023-01-27

Improvements for MsReport report generation

### Changed
- (!) Renamed console script "xlsx_report" to "xlsxreport"
- (!) Renamed console script "xlsx_report_setup" to "xlsxreport_setup"
- Columns retrieved for "Sample group" blocks now must contain the group tag and a
  sample name. Columns not containing a sample name are ignored. For example, using the
  tag "Intensity" will no longer include columns such as "Intensity" or
  "Intensity total".
- Renamed the "qtable_proteins.yaml" config file to "msreport_lfq_protein.yaml"
- Updated "msreport_lfq_protein.yaml" config file
  - Changed columns in the "protein_features" block
  - Changed comparison group tag from "logFC" to "Ratio [log2]"
  - Added new format for "Ratio [log2]"
  - Changed formatting of the quantified_events block  
- Updated console ouput for the "xlsxreport_setup" console script.

## [0.0.4] - 2022-10-19

Group and hide remaining columns

- Changes behavior of the "append_remaining_columns" option. Now the
  unspecified columns that are added to the end of the excel sheet
  are grouped and hidden.

## [0.0.3] - 2022-10-10

Installation fix

- Fixes issues of missing .yaml config files for installation.

## [0.0.2] - 2022-09-08

Adds remaining columns to report

- Added option to add all unspecified columns to the end of the excel sheet.
- Added documentation of the config file format.
- The config file argument "remove_tag" does not affect comparison groups
  anymore, as the sample comparison string is now always removed from the
  header and added to the supheader.
- Minor changes to the default config files.
- The xlsx_report_setup script now prints its progress to the console.

## [0.0.1] - 2022-09-07

First functional version

- Initial unstable version of XlsxWriter
