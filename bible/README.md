# Bible text

One file for each book: `ta/` Tamil, `en/` English. Each file is a list of chapters, and each chapter is a list of verses in order.

- **Tamil:** Old Version (O.V.), 1957 edition of the Bible Society of India and Ceylon. Typed by volunteers of The Free Bible Foundation (tfbf.in), who state that this edition is in the public domain in India: https://github.com/tfbf/Bible-Tamil-Sathiyavedam-1957
- **English:** King James Version (public domain): https://github.com/aruljohn/Bible-kjv

Changes made to the Tamil files: HTML codes such as `&quot;` turned back into marks, a stray `/` removed at Genesis 4:1, and `&#39;` read as `;` at 2 Chronicles 30:15. No other words or marks were changed.

If a file is corrected later, change `BIBC` in `index.html` so that phones fetch the files again.

## Licence of the Tamil files

MIT License

Copyright (c) 2019 The Free Bible Foundation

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
