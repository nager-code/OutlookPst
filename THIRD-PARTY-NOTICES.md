# Third-party notices

OutlookPst is licensed under the MIT License (see `LICENSE`).

## PST Builder

The writer of OutlookPst (`src/OutlookPst`, `src/OutlookPst.Eml`, `src/OutlookPst.Pim`) started from the sources
of PST Builder, <https://github.com/duplicati/PST-Builder> at commit `5e74470` (version 1.4.1), a fork of
<https://github.com/ml6719/PST-Builder>. The first commit of this repository after the initial one holds those
sources as they were taken over; the following commits rework them.

```
MIT License

Copyright (c) 2026 PstBuilder contributors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## libpff documentation

[MS-PST] does not describe everything Outlook writes. The layout of the tables of type 0xAC
(`src/OutlookPst/Ltp/TableContext.cs`) and the reference for files with 4K pages follow the format documentation of
libpff, "Personal Folder File (PFF) format" by Joachim Metz (<https://github.com/libyal/libpff>, licensed under the
GNU Free Documentation License 1.3). No text or code of it is part of OutlookPst.

## Dependencies

| Component | Used by | License |
|---|---|---|
| [MimeKit](https://github.com/jstedfast/MimeKit) (MimeKit.Core) | `OutlookPst.Eml` | MIT |

## Used by the tests only (not part of the packages)

| Component | Use | License |
|---|---|---|
| [xUnit.net](https://github.com/xunit/xunit) | Test framework | Apache 2.0 |
| [XstReader.Api](https://github.com/iluvadev/XstReader) | Independent reader that checks written files | Microsoft Public License (Ms-PL) |
| [Enron PST corpus](https://huggingface.co/datasets/intellekthq/enron-ferc-pst) (EDRM Enron v2, prepared by intellekthq) | Real Outlook files for the reader tests; downloaded at test time, not distributed | CC BY 3.0 US |
| Test files of [java-libpst](https://github.com/rjohnsondev/java-libpst) (`dist-list.pst`, `example-2013.ost`, `passworded.pst`) | PSTs and an OST with 4K pages written by Outlook, for the reader tests; downloaded at test time, not distributed | Apache 2.0 |
| Test files of the [PST File Format SDK](https://github.com/enrondata/pstsdk) (`sample2.pst`, `test_ansi.pst`, `submessage.pst`) | Two PSTs in the ANSI format and one with an attached message, for the reader tests; downloaded at test time, not distributed | Apache 2.0 |
| Test files of [Apache Tika](https://github.com/apache/tika) (`testPST.pst`, `testPST_variousBodyTypes.pst`) | PSTs with bodies in HTML, rich text and plain text, for the reader tests; downloaded at test time, not distributed | Apache 2.0 |

[MS-PST]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-pst/
