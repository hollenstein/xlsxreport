# XlsxReport
[![Project Status: Active – The project has reached a stable, usable state and is being actively developed.](https://www.repostatus.org/badges/latest/active.svg)](https://www.repostatus.org/#active)
[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.15129818.svg)](https://doi.org/10.5281/zenodo.15129818)
![Python Version from PEP 621 TOML](https://img.shields.io/python/required-version-toml?tomlFilePath=https%3A%2F%2Fraw.githubusercontent.com%2Fhollenstein%2Fxlsxreport%2Fmain%2Fpyproject.toml)
[![pypi](https://img.shields.io/pypi/v/xlsxreport)](https://pypi.org/project/xlsxreport)
[![CI](https://github.com/hollenstein/xlsxreport/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/hollenstein/xlsxreport/actions/workflows/ci.yml)

**XlsxReport** is a Python library that automates the creation of formatted Excel reports from tabular data.


## Table of Contents

- [What is XlsxReport?](#what-is-xlsxreport)
- [Getting Started with a simple example](#getting-started-with-a-simple-example)
- [Installation](#installation)
    - [Setting up the user template directory](#setting-up-the-user-template-directory)
    - [Installation when using Anaconda](#installation-when-using-anaconda)
- [Additional project information](#additional-project-information)
    - [Documenation](#documenation)
    - [Upcoming features and work in progress](#upcoming-features-and-work-in-progress)
    - [Do you have feedback or need help?](#do-you-have-feedback-or-need-help)
- [How to cite](#how-to-cite)


## What is XlsxReport?

Well-formatted Excel reports are important for presenting and sharing data in a clear and structured manner with collaborators, in publications, and for the manual inspection of results. However, creating these reports manually is time-consuming, tedious, and has to be repeated for every new dataset and analysis. XlsxReport was developed to streamline the process of turning tabular data into formatted Excel reports. By automating this task, XlsxReport allows the creation of consistent, publication-ready Excel reports with minimal effort.

XlsxReport uses YAML template files to define the content, structure, and formatting of the generated Excel reports. The library provides a command line interface and a Python API, allowing users to create Excel reports by applying table templates to tabular data. Although XlsxReport has been developed for quantitative mass spectrometry data, its versatile design makes it suitable for any type of tabular data.

XlsxReport is actively developed as part of the computational toolbox for the [Mass Spectrometry Facility](https://www.maxperutzlabs.ac.at/research/facilities/mass-spectrometry-facility) at the Max Perutz Labs (University of Vienna).

## Getting Started with a simple example

With XlsxReport, generating reproducibly formatted Excel reports from your data analysis pipeline is a breeze - simply create a YAML table template once and execute a single command on the command line to create Excel reports whenever needed.

Give it a try by using the provided example files in the `examples` directory. The `examples` directory contains a "proteinGroups.txt" file from MaxQuant, which can be turned into a formatted Excel report with the included default table template file "maxquant.yaml".

After installing XlsxReport, you can create an Excel report by running the following command in the command line:

```shell
xlsxreport compile examples/proteinGroups.txt maxquant.yaml
```

This command will create an Excel file named "proteinGroups.report.xlsx" in the same directory as the input file. The Excel file contains the data from the input file formatted according to the instructions in the table template.

You can achieve the same result using the Python API with the following code:

```python
import pandas as pd
import xlsxreport

table = pd.read_csv("./examples/proteinGroups.txt", sep="\t")
template = xlsxreport.TableTemplate.load(xlsxreport.get_template_path("maxquant.yaml"))
xlsxreport.write_report(table, template, "./examples/proteinGroups.report.xlsx")
```

For reports with several tabs or a table of contents, use `xlsxreport.ReportBuilder`.

> _**NOTE:** The `xlsxreport compile` command and the `xlsxreport.get_template_path` Python function first check if a valid file path is provided. If not, they search the user template directory and finally the default templates bundled with XlsxReport. This lets you use bundled templates right away and override or extend them in the user template directory without specifying full paths._


## Installation

If you do not already have a Python installation, we recommend installing the [Anaconda distribution](https://www.anaconda.com/download) or [Miniconda](https://docs.anaconda.com/free/miniconda/index.html) distribution from Continuum Analytics, which already contains a large number of popular Python packages for Data Science. Alternatively, you can also get Python from the [Python homepage](https://www.python.org/downloads/windows). Note that XlsxReport requires Python version 3.12 or higher.

The following command will install the latest version of XlsxReport and its dependencies from PyPi, the Python Packaging Index:

```shell
pip install xlsxreport
```

To uninstall the XlsxReport library use:

```shell
pip uninstall xlsxreport
```


### Setting up the user template directory

The default templates bundled with XlsxReport can be used by name directly after installation. If you want to customize them or store your own templates so they can be used by name, put them in the user template directory. This is the XlsxReport folder in the application data of your user account, for example "C:/Users/user_name/AppData/Local/XlsxReport" on Windows. Templates in this directory take precedence over bundled templates with the same filename.

The following command prints the path of this directory. Including the `--reveal` flag creates it if it does not exist yet and opens it in the file explorer:

```shell
xlsxreport templates dir --reveal
```

To list the templates that can be used by name, and whether they are bundled or in the user template directory, run:

```shell
xlsxreport templates list
```

To start a new template from the bundled starter template, run:

```shell
xlsxreport init
```

To copy and customize an existing bundled or user template (for example `maxquant.yaml`), run:

```shell
xlsxreport init --from maxquant.yaml -o my_maxquant.yaml
```

To add a template file to the user template directory so it can be used by name, run:

```shell
xlsxreport templates add my_template.yaml
```

> _**NOTE:** The `xlsxreport appdir` command is deprecated. Use the `xlsxreport templates` commands instead._


### Installation when using Anaconda

To install the XlsxReport package using Anaconda, you need to either activate a custom conda environment or install it into the default base environment. Open the Anaconda Navigator, activate the desired conda environment or use the base environment, and then open a command line by running the "CMD.exe" application. Finally, use the `pip install` command as previously before.


## Additional project information


### Documenation

The documentation of XlsxReport is work in progress. In the meantime, you can find a detailed description of the table template and its formatting options in the [DOCUMENATION.md](https://github.com/hollenstein/xlsxreport/blob/main/DOCUMENTATION.md) file on the GitHub repository.

The Python API is currently documented only in the source code. The stable public API comprises the functions and classes that are directly present in the `xlsxreport` namespace, please refer to the `src/xlsxreport/__init__.py` file for more information

For more information about the **command line interface**, you can run the following command:

```shell
xlsxreport --help
```

To get help for a specific command (`compile`, `init`, `inspect`, `reference`, `templates`, or `validate`), you can run:

```shell
xlsxreport <command> --help
```

To look up the section parameters, settings and common format properties that a template can have in the installed version, with their types, defaults and descriptions, run the following command. Add a name, for example `tag` or `bg_color`, to show only this parameter:

```shell
xlsxreport reference
```

You can find a comprehensive record of changes in the [CHANGELOG.md](https://github.com/hollenstein/xlsxreport/blob/main/CHANGELOG.md) file.


### Upcoming features and work in progress

The library has reached a stable state and we are currently working on **extending the documentation** and adding **minor feature enhancements**. In addition, we are planning to release a **simple GUI** for creating Excel reports that provides the same functionality as the command line interface and lowers the barrier for users who are not comfortable with using the command line.

### Do you have feedback or need help?

If you have any feature requests, suggestions, or bug reports, please feel free to open an issue on the [GitHub issue tracker](https://github.com/hollenstein/xlsxreport/issues).

You don't know how to use the library, or you have a question? Please feel free to contact us via email or on GitHub. We are happy to help you get started with XlsxReport and answer any questions you might have.


## How to cite

If you use XlsxReport to generate Excel reports for your research or publications, please include the following citation and consider giving the project a star on GitHub.

> Hollenstein, D. M., & Hartl, M. (2025). hollenstein/xlsxreport: v0.1.0 (0.1.0). Zenodo. https://doi.org/10.5281/zenodo.15129818