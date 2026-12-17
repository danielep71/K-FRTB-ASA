# K-FRTB-ASA user manual, version 0.4.0

The source of the user manual for K-FRTB-ASA 0.4.0. The PDF built from it is
attached to the
[0.4.0 GitHub release](https://github.com/danielep71/K-FRTB-ASA/releases/tag/v0.4.0);
it is not stored in this repository.

| File | Contents |
| --- | --- |
| [`K-FRTB-ASA_v0.4.0_User_Manual.md`](K-FRTB-ASA_v0.4.0_User_Manual.md) | The manual, in pandoc Markdown |
| `header.tex` | The LaTeX header the PDF build needs (`\Needspace`, the link color `KBlue`) |

The Markdown is written for pandoc and LaTeX: page-break commands
(`\Needspace`, `\newpage`) and display formulas in `\[ … \]` appear as plain
text when the file is viewed on GitHub. Read the PDF.

## Status

Written for 0.4.0 (17 December 2026), after the release was published: the
tag `v0.4.0` does not hold this folder, and the PDF is added to the release
with a checksum file of its own, `SHA256SUMS-manual.txt`, while the assets
published first stay as they are (#590).

The manual is written for someone who receives only the workbook
`K-FRTB-ASA_0.4.0.xlsm` and `SHA256SUMS.txt`: it does not mention the source
repository, building the workbook from source or the release process, and of
the testing it gives only the summary result. It describes the production
workbook as released, read from the published file: its 32 sheets, the
header notes, the ribbon tab, the buttons and the absence of the test
modules, so that **Run regression test** has no macro. It quotes the totals of
the sample portfolio, which are those of `Test_Expected` in that workbook. It
also records one stale sentence of the workbook, the row *Does not cover* of
`Home`.

It has no screenshots. The pictures in [`docs/assets/screenshots`](../../assets/screenshots)
were taken before 0.4.0, with the Basel references, the earlier name of the
run button and no securitization or staging sheets, so they would mislead.
Pictures of the 0.4.0 workbook in desktop Excel can be added to a later
version of the manual.

## Building the PDF

Requires pandoc 3 and a XeLaTeX distribution with the `needspace` package
(for example TeX Live with `texlive-xetex` and `texlive-latex-extra`) and the
DejaVu fonts. From this folder:

```sh
pandoc K-FRTB-ASA_v0.4.0_User_Manual.md \
  --from markdown+tex_math_single_backslash \
  --pdf-engine=xelatex --toc --number-sections \
  -H header.tex -V geometry:margin=2cm -V fontsize=10pt \
  -V mainfont="DejaVu Sans" -V monofont="DejaVu Sans Mono" \
  --resource-path=. -o K-FRTB-ASA_User_Manual_0.4.0.pdf
```

Edit the Markdown, not the PDF. A later version of the manual goes in its own
folder (`docs/user-manual/v0.5.0/` and so on); once the 0.4.0 PDF is attached
to the release, this folder stays as released.
