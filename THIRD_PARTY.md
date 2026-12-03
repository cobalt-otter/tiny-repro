# Third-party notices

TinyRepro uses the Python standard library. Python is supplied by the user and carries its own Python Software Foundation license.

## ddmin

The row search in `tinyrepro/ddmin.py` adapts Andreas Zeller's published Python 3 `ddmin()` from [Reducing Failure-Inducing Inputs, The Debugging Book](https://www.debuggingbook.org/html/DeltaDebugger.html#Delta-Debugging). The local changes specialize it to ordered row indices, express the checker as a predicate, bound the search externally and test the empty complement for header-only failures. The original algorithm is described by Andreas Zeller and Ralf Hildebrandt in [Simplifying and Isolating Failure-Inducing Input](https://doi.org/10.1109/32.988498). Picire implements this algorithm as a configurable framework. No Picire package is required here.

[Upstream source-code license](https://github.com/uds-se/debuggingbook/blob/master/LICENSE.md)

MIT License

Copyright (c) 2018-2021 CISPA, authors, and contributors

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

## Development and CI

The optional package build uses setuptools and wheel. CI uses GitHub's actions/checkout and actions/setup-python (MIT). These tools are not bundled with the command-line program.
