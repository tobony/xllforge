# Argument help while typing

Excel shows the descriptions of add-in functions only in its Insert Function and Function
Arguments dialogs. The free add-in
[Excel-DNA IntelliSense](https://github.com/Excel-DNA/IntelliSense) (MIT licence) also shows
them next to the cell while you type:

```text
=XF.ADD(2,
  XF.ADD(a, b)
  Adds two numbers
  b: Second number
```

It works for every add-in that ships a description file. xllforge writes that file.

## For users

1. Install the xllforge add-in as usual. The installer copies `<add-in>.intellisense.xml`
   next to the `.xll`; the two files must stay together and have the same name.
2. Download `ExcelDna.IntelliSense64.xll` for 64-bit Excel, or `ExcelDna.IntelliSense.xll`
   for 32-bit, from the
   [official releases](https://github.com/Excel-DNA/IntelliSense/releases). It is a program by
   other authors, and [Excel blocks downloaded add-ins](INSTALL.md#blocked-files) until you
   unblock them.
3. Add it under File > Options > Add-ins > Excel Add-ins > Go > Browse.

The order in which the add-ins are loaded does not matter. Without the IntelliSense add-in
the file has no effect.

## For authors

There is nothing to do: `help` and `args(...)` of [`#[xl_fn]`](MACRO.md) are the
descriptions. `cargo xllforge build` and `package` write the file next to each XLL in
`dist/`, and the release zips contain it. `--no-intellisense` leaves it out.

To see the descriptions, or to make a reference for your users:

```text
cargo xllforge describe
cargo xllforge describe --format markdown -o FUNCTIONS.md
```

The reference lists the functions by category, each with its description, its syntax and a
table of the arguments. See [TOOL.md](TOOL.md#describe).

Good to know:

- **Building runs your add-in.** The tool loads the finished XLL and calls `xlAutoOpen`,
  as Excel does. No worksheet function is called.
- **Both files come from one build.** A program can only load an XLL of its own bitness, so
  the 64-bit tool describes the 32-bit XLL with the 64-bit build of the same source. For
  `--target x86` it makes that build too. If your list of functions depends on
  `cfg(target_arch)`, the file for the other bitness is wrong.
- Excel's limits apply, because the file contains what Excel receives: 255 characters for
  each text and for the list of argument names.
- On a system where the tool cannot load an XLL (Windows on ARM, or a tool built for a
  target other than MSVC), `build` prints a note and writes no file.

## The file format

There is no published schema. The format is what the reader accepts, so the following is
taken from its source at commit
[`2f547ff`](https://github.com/Excel-DNA/IntelliSense/commit/2f547ff9e391985c9294e1be1a267c5b7f4b8c44)
(version 1.9.0) and was tested with the released files of that version.

| Question | Answer | Source |
|---|---|---|
| Name and place | `Path.ChangeExtension(xllPath, ".intellisense.xml")`: the folder and base name of the loaded `.xll` | [`ExcelDnaIntelliSenseProvider.GetXmlPath`](https://github.com/Excel-DNA/IntelliSense/blob/2f547ff9e391985c9294e1be1a267c5b7f4b8c44/Source/ExcelDna.IntelliSense/Providers/ExcelDnaIntelliSenseProvider.cs), [wiki](https://github.com/Excel-DNA/IntelliSense/wiki/Usage-Instructions#external-intellisensexml-file) |
| Which add-ins | Every module in the Excel process whose extension is `.xll`; not only those made with Excel-DNA. If the XLL is already loaded, the extension must be in lower case | The same file, `GetLoadedXllPaths` and `ProcessLoadNotification` |
| When it is read | When the later of the two add-ins is loaded; changes after that are not noticed | The same file |
| Namespace | `http://schemas.excel-dna.net/intellisense/1.0`, exactly | [`XmlIntelliSense.Namespace`](https://github.com/Excel-DNA/IntelliSense/blob/2f547ff9e391985c9294e1be1a267c5b7f4b8c44/Source/ExcelDna.IntelliSense/Providers/XmlIntelliSenseProvider.cs) |
| Elements | `IntelliSense` > one `FunctionInfo` > `Function`* > `Argument`* | The same file, `XmlIntelliSense` and `XmlFunctionInfo` |
| Attributes | `Function`: `Name`, `Description`, `HelpTopic`. `Argument`: `Name`, `Description` | [`FunctionInfo`](https://github.com/Excel-DNA/IntelliSense/blob/2f547ff9e391985c9294e1be1a267c5b7f4b8c44/Source/ExcelDna.IntelliSense/Providers/IIntelliSenseProvider.cs) |
| Encoding | `File.ReadAllText`: UTF-8 works with and without a mark | `XmlRegistrationInfo.Refresh` |
| Errors | One mistake discards the whole file. Only the log says so | `XmlIntelliSense.Parse` |

```xml
<?xml version="1.0" encoding="utf-8"?>
<IntelliSense xmlns="http://schemas.excel-dna.net/intellisense/1.0">
  <FunctionInfo>
    <Function Name="XF.ADD" Description="Adds two numbers">
      <Argument Name="a" Description="First number" />
      <Argument Name="b" Description="Second number" />
    </Function>
  </FunctionInfo>
</IntelliSense>
```

- The sample [`VBAFunctions.IntelliSense.xml`](https://github.com/Excel-DNA/IntelliSense/blob/2f547ff9e391985c9294e1be1a267c5b7f4b8c44/VBASamples/VBAFunctions.IntelliSense.xml)
  in the same repository has another namespace, `http://excel-dna.net/intellisense/1.0/`,
  which the reader does not accept. Do not copy from it.
- Line breaks and tabs are written as `&#10;`, `&#13;` and `&#9;`, because a parser turns
  literal ones in attributes into spaces. The tooltip shows several lines. Control characters
  are not allowed in XML and become U+FFFD.
- xllforge has no help topics, so it writes no `HelpTopic`. Categories are not part of the
  format.

## If no tooltip appears

- Check that the `.intellisense.xml` is next to the `.xll` that Excel loaded, with the same
  name, and that both add-ins are ticked in the Add-ins dialog.
- The IntelliSense add-in writes a log to `%TEMP%\ExcelDna.IntelliSense.log` (seen with
  version 1.9.0). It does not list the functions. For a detailed log, set these environment
  variables before Excel starts
  ([source](https://github.com/Excel-DNA/IntelliSense/blob/2f547ff9e391985c9294e1be1a267c5b7f4b8c44/Source/ExcelDna.IntelliSense/LoggingSettings.cs)):

  ```text
  EXCELDNA_INTELLISENSE_DIAGNOSTICS_SOURCE_LEVEL=Verbose
  EXCELDNA_INTELLISENSE_DIAGNOSTICS_FILE_LEVEL=Verbose
  EXCELDNA_INTELLISENSE_DIAGNOSTICS_FILE_NAME=C:\Temp\intellisense.log
  ```

  It lists each function it has read, such as `XF.ADD(2) - Adds two numbers`, and warns about
  a file it cannot read.

## What was tested

With Excel 2021, 64-bit, version 16.0.20326, and Excel-DNA IntelliSense 1.9.0, by
`tests\intellisense-e2e\run.ps1` (see [TESTING.md](TESTING.md#argument-help-while-typing)):
the tooltip shows the function, its description and the current argument, in both load
orders, and does not appear without the file. The same holds for an add-in created with
`cargo xllforge new`.

- **Not tested:** 32-bit Excel, and other versions of the IntelliSense add-in.
- If a *script* ends Excel with `Application.Quit` while the IntelliSense add-in is loaded,
  the Excel process stays. This also happens without any xllforge add-in. Excel closed
  through its window exits normally.
