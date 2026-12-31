# Iguana LaTeX for Microsoft Word

Write LaTeX in Word, preview the result, and insert it as an inline image. Select that image later to edit the original source. The add-in supports equations, TikZ diagrams, CircuitikZ schematics, and Word's native equation numbering and cross-references.

**[New in Iguana LaTeX 2.6](#choose-a-math-font)** · Choose one of six math fonts, preview a change and save a default for new equations. Both COM and VBA keep the font with the Word image.

[Number an equation and insert cross-references](#number-and-cite-an-equation)

**Project origin.** This independent Word add-in was inspired by [IguanaTeX, the original LaTeX add-in for Microsoft PowerPoint](https://www.jonathanleroux.org/software/iguanatex/). The idea of rendering LaTeX as an image and reopening its source comes from that workflow. This project implements the workflow separately for Word and adds Word fields for numbering and citations. It has no official affiliation with the IguanaTeX project.

## Install both add-ins on Windows

**[Download Office-Addins-Setup.exe](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/downloads/Office-Addins-Setup.exe)**

Installer **1.5.3** adds **Iguana LaTeX 2.6** to Word and **Python Figures 1.5.1** to Word, PowerPoint and Excel. Both repositories offer the same file. Run it once per Windows account.

1. Use Windows 10 or 11 x64, 64-bit desktop Office and .NET Framework 4.8. Save your work and close all three Office apps.
2. Verify the download before opening it. This release is unsigned. Follow your organization's software policy. In PowerShell, run the following command from the download folder and compare the result with the SHA-256 below.

   ~~~powershell
   Get-FileHash .\Office-Addins-Setup.exe -Algorithm SHA256
   ~~~

   SHA-256: **F1051ACE23990F9747D5B120346AAF17345810DC88D161C22FB2FA1F46F1B5BF**

3. Open the installer, choose **Next → Install** and stay online. Setup downloads about 108 MB of verified dependencies, including a private Python runtime, Matplotlib, Schemdraw, Tectonic and Poppler. No separate Python or LaTeX setup is required.
4. Choose **Open the tutorial examples folder** if desired, then **Finish**. You can also find **Tutorial examples** in the Start menu.
5. Open a blank Word document and check both tabs. Try **Iguana LaTeX → New Formula** in Quick mode. Turn Quick mode off for TikZ and CircuitikZ. The first full render may download more packages. In **Python Figures**, choose **Matplotlib**, press **F5**, then choose **Insert Figure**. Only run trusted code.

If a tab is missing, restart Office and check **File → Options → Add-ins → COM Add-ins → Go**. To uninstall, close Office and remove **Iguana LaTeX and Python Figures** from Windows Installed apps. Setup replaces earlier COM registrations but leaves standalone files in place. To return to a separate COM edition after removal, run its installer again. Disable duplicate native templates if needed.

[Installer source, build instructions and tests](installer/BUILD.md)

## Edit and copy Python figures

Open **Python Figures → Help** in Word, PowerPoint or Excel, or press **F1** in the Python editor. The offline guide works in English and Portuguese. It includes a first plot, two scripts you can copy and a troubleshooting section. [See the illustrated Python Figures guide on GitHub](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins#create-a-figure).

For Word equations and references, see [Try an equation](#try-an-equation), [Draw a circuit](#draw-a-circuit) and [Number and cite an equation](#number-and-cite-an-equation).

The combined installer includes the COM edition of **Python Figures 1.5.1**. The COM and native VBA editions both store the Python script, style, output preference, DPI and transparency with each picture. You can close the file and edit the figure later without a separate `.py` file. Readers can view the picture without the add-in.

**Do I need to install Python?** The COM installer and the VBA setup helper (`PrepareEditor.cmd`) automatically prepare private Python environments with **NumPy, Matplotlib, Schemdraw and Pillow**. Stay online during setup. The 30 built-in examples need no manual Python installation. Your own scripts may require additional packages in the environment used by the add-in. Anyone can view the pictures in Office without installing Python.

### What changed in Python Figures 1.5.1

- Under **Python Figures → Sequences**, **Table**, **Figure**, **Chart** and **Exhibit** each insert only a number. Type your own label in any language. **Cross-reference** inserts the matching number. Choose **Update References** after reordering items. Iguana LaTeX equations remain separate.
- In Word, use the main text. In PowerPoint, use one number or reference per text box. In Excel, choose a blank unmerged cell outside a structured table and type the label in an adjacent cell. Existing 1.5 captions and links are preserved. The automatic caption editor and list insertion commands have been removed.
- **Manage Figures** locates and duplicates pictures. **Appearance** personalizes Matplotlib plots. **History** saves previous versions and recovery drafts, including embedded data, on the local computer. Open History to clear or disable it. **Diagnostics** checks the rendering environment.
- In **Defaults** select **Português** to translate the main commands and restart Office.

### Python Figures tools

- **From Data** plots a selected Excel range or imported CSV, TSV, XLSX or XLSM values. Use headings in the first row. **Plot columns** generates a script. **Edit Figure → Data → Apply DATA** updates the embedded values. Review the data before sharing. The original workbook is unnecessary for this snapshot.
- **Parameters** updates numeric assignments in your script. In the capacitor example, set R to 2000 to see a 200 ms time constant.
- **My Figures** stores named models with previews and favorites across Office. Use **Save to Library** after previewing. **Save PDF** exports compatible plots as vector graphics.

- **Gallery** opens 30 editable examples in circuits, control, power and data analysis. Try **Bode plot** and press **F5** after reviewing the code.
- **Style** offers Original, Journal, Report, Slides and Grayscale. The picture keeps its style and preferred format when you copy it between COM and VBA 1.5.1.
- **Defaults** saves your preferred style, DPI, transparency, SVG option and editor text size for new figures across all three applications. **Edit Figure** restores the settings stored in the selected picture.

[See the gallery and learn how to choose a style](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins#gallery-styles-and-defaults)

### Editor controls and formats

- **Vector graphics.** Press **F5** to preview a plot or circuit. With the initial defaults, **Insert as SVG** is selected when Matplotlib or Schemdraw produces a vector version. Clear it to insert a PNG. **Save PDF**, **Save SVG** and **Save PNG** export separate files. Scripts that produce only pixels use PNG automatically. Photos and raster layers remain pixels inside SVG.
- **Sizing in Office.** Choose **Insert Figure**, then drag a corner handle in Word, PowerPoint or Excel. New pictures start at 12 cm wide when space allows. **Update Figure** keeps the width you set and adjusts the height to the new proportions.
- **Editor.** Python syntax highlighting and line numbers are on by default. Use **A− / A+** or **Ctrl + mouse wheel** to zoom the code. Use **− / +** and **Fit** to inspect the preview. Zoom affects only the editor.
- **Copy code.** Select one picture and choose **Python Figures → Copy Python Code** to copy the embedded script without running it. Inside the editor, **Copy Code** copies the current text, including unsaved edits.

Both editions read scripts embedded by 1.1, 1.2, 1.3 and 1.4. To continue working with an older Office installation that cannot edit SVG, clear **Insert as SVG** before inserting or updating a picture. The Office file keeps the editable script. Exported SVG and PNG files are for viewing and sharing.

### Edit a figure

1. Select one picture. In Word, use **In Line with Text**. In Excel, select the picture itself so its sizing handles appear.
2. Choose **Python Figures → Edit Figure**. Review the restored script before running it. Opening the editor does not run Python.
3. Change the code and press **F5** to preview. Choose **Update Figure**, then save the Office file.

Try the built-in **Matplotlib** example. Insert the figure, reopen it with **Edit Figure** and change the resistance from `1000` to `2000` ohms. In the 1.5.1 example the time label updates automatically. In older scripts, adjust any fixed label to `200 ms`. Press **F5** and check the time axis before updating.

### Copy between Word, PowerPoint and Excel

1. Select the picture and press **Ctrl+C**. In Excel, copying a cell range or using **Copy as Picture** can discard the script.
2. In the destination, click in the Word document, select a PowerPoint slide or choose an Excel cell. Press **Ctrl+V** using the default paste option.
3. Select the pasted picture and choose **Python Figures → Edit Figure**. Each copy has its own code. Editing the copy leaves the original unchanged.

Updates replace the picture, so check any animations, effects or links afterward.

### Python Figures COM and VBA compatibility

**Python Figures 1.5.1 uses the same picture format in both editions.** You can create a figure with COM and edit it with native VBA, or start with VBA and edit with COM. Only one edition needs to be active in each application.

For example, copy a picture from PowerPoint running COM and paste it into Word running VBA. In Word, select the picture, choose **Python Figures → Edit Figure**, review the code, press **F5** and choose **Update Figure**. Save the document. A colleague using COM can reopen the updated figure without a separate `.py` file.

**All 36 automated picture editing tests passed** in the 1.5 compatibility run on desktop Office for Windows. The first two result columns cover the 18 cross-edition tests. The last two cover the same workflows within a single edition. Each arrow points from the edition that created the figure to the one that edited it.

| Created in | Edited in | COM → VBA | VBA → COM | COM → COM | VBA → VBA |
| --- | --- | :---: | :---: | :---: | :---: |
| Word | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Word | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Word | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| PowerPoint | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | Word | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | PowerPoint | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |
| Excel | Excel | ✅ Pass | ✅ Pass | ✅ Pass | ✅ Pass |

Two VBA pastes from PowerPoint needed a second attempt, one into Word and one into Excel. The tests opened a copy of the original file within the same application and used normal copy and paste between applications. Each test resized the original picture to 271 points (about 9.56 cm), saved and reopened the destination, then checked the code and settings. The edit changed R from 2 to 3 kΩ using the parameter editor logic, updated the embedded table from 5 to 4 V, switched from Journal to Report, raised the resolution from 160 to 170 DPI and turned off transparency. After saving and reopening, the new code and settings were intact, the SVG paths had changed and the width was preserved.

**Copy Python Code** also passed in each of the six application and edition combinations. Separately, all 30 gallery examples rendered in all nine styles, producing 270 sets of PNG, SVG and PDF files.

The tests called COM commands and VBA macros directly with the shared editor. Both Excel editions started from a selected range. Test adapters selected an automated editor and reported errors to the test runner. Ribbon clicks and Paste Special were outside the test scope.

### Number sequence tests in Python Figures 1.5.1

| Windows desktop application | COM insertions | VBA insertions | Number references |
| --- | --- | --- | --- |
| Word | 4 of 4 | 4 of 4 | 2 of 2 |
| PowerPoint | 4 of 4 | 4 of 4 | 2 of 2 |
| Excel | 4 of 4 | 4 of 4 | 2 of 2 |

In each application, tests called the installed COM handlers and loaded VBA macros directly. COM created the first number in each of the four sequences. VBA continued each sequence at 2 in the same file. Both editions inserted a number reference and refreshed it. The 24 numbers and six references were checked in the saved Office files. Separate tests covered reordering, saving and reopening. The tests exercised the commands and reference picker without clicking the ribbon.

Version 1.5.1 also refreshed six files from 1.5 using the other edition in the same application. All 36 earlier link destinations, figure lists and embedded Python sources passed a second check of the saved files.

### Earlier caption compatibility tests in Python Figures 1.5

These results document the previous caption workflow. Version 1.5.1 uses the number sequences described above.

| Same file reopened in the other edition | COM → VBA | VBA → COM |
| --- | --- | --- |
| Word | ✅ Pass | ✅ Pass |
| PowerPoint | ✅ Pass | ✅ Pass |
| Excel | ✅ Pass | ✅ Pass |

In these six additional tests the first edition created a caption, six linked references and a list of figures. The other edition edited the Python code and data, renamed the ID, changed the caption and inserted a numbered figure ahead of it. After refreshing, saving and reopening the file, the original figure was **Figura 2**. The list, six reference formats and all **36 hyperlink destinations** were checked in the saved Office files. Test adapters supplied dialog values to the shared reference engine.

The tests used one file at a time. Numbering and references belong to each destination file. In a separate Word test, chapter numbers (1.1 and 1-1), Roman numerals, duplicate ID detection and exclusion from the list also passed.

**If the code is missing**, check that you installed version 1.5.1. The [native VBA edition](https://github.com/angelohafner/python-figures-for-microsoft-word-powerpoint-and-excel-matplotlib-and-schemdraw-png-add-ins#optional-standalone-native-add-ins) also supports editing with its updated shared editor. For an older PowerPoint figure that still opens in the editor, use **Edit Figure → F5 → Update Figure** in the original presentation once before copying. For a picture with no embedded script, use **Open .py** or paste the original code, preview and update it. Exporting a PNG, pasting as a bitmap or clearing the picture title can remove the script.

**Before sharing**, remove secrets from the script. Anyone with the file can recover it. External data files and imported packages must be available separately on the computer that runs the code. Only run scripts you trust.

[Watch the Windows installation tutorial on YouTube](https://youtu.be/yYLnxWQPEJs) · [Follow the hands-on RC circuit tutorial](https://youtu.be/GgJbzO8BhnE)

**[Watch the installation and usage tutorials on YouTube](https://www.youtube.com/playlist?list=PLVGxsPiT4zko)**

> **Using the RC video with version 1.5.1** · The circuit and equations still apply. Use **Insert Figure** in place of **Insert PNG**. To change an existing picture, select **Edit Figure**, press **F5** after editing, then choose **Update Figure**. Drag a corner in Office to resize. Saving a separate `.py` file is optional. The current editor supports both SVG and PNG.

The playlist covers installation and walks you through an RC circuit report in Word, from numbering and cross-referencing equations to drawing the circuit with Schemdraw and plotting charging curves with Matplotlib.

## RC circuit tutorial files

**[Download all five example files (ZIP)](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/downloads/RC-examples.zip)** or follow along with the [hands-on tutorial on YouTube](https://youtu.be/GgJbzO8BhnE).

| Download | What to try |
| --- | --- |
| [RC-example.docx](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/examples/rc-circuit/RC-example.docx) | Open the finished Word report with a numbered equation, a cross-reference, the circuit and the comparison plot. |
| [RC-equation.tex](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/examples/rc-circuit/RC-equation.tex) | Paste the expression into **New Formula** in Iguana LaTeX and select **Quick mode**. |
| [RC-circuit.py](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/examples/rc-circuit/RC-circuit.py) | Draw the 5 V circuit with a 1 kΩ resistor and a 100 µF capacitor in Schemdraw. |
| [RC-baseline.py](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/examples/rc-circuit/RC-baseline.py) | Plot the capacitor voltage and locate the 100 ms time constant in Matplotlib. |
| [compare_rc.py](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/examples/rc-circuit/compare_rc.py) | Use **Edit Figure** to compare the charging curves for 1 kΩ and 2 kΩ. |

In Python Figures, choose **Open .py**, select a script and press **F5**. The Schemdraw example uses the `OUTPUT`, `DPI` and `TRANSPARENT` variables supplied by the add-in.

## Optional standalone downloads for Windows

- **[Word template package (.zip)](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/downloads/IguanaLaTeX-Word-English.zip)** — recommended for installation from Word. Extract the entire archive and keep the editor in the included `bin` folder.
- [IguanaLaTeX.dotm](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/IguanaLaTeX.dotm) — template only. Use this if you already have the version 2.6 editor installed or the matching `bin` folder beside the template.
- [COM add-in package (.zip)](https://github.com/angelohafner/iguana-latex-for-microsoft-word-equation-editor-tikz-circuitikz-numbering-and-cross-references/raw/refs/heads/main/downloads/IguanaLaTeX-COM-English.zip) — alternative installation for the current Windows user. Extract the archive, close Word, and run `Install.cmd`. Use `Uninstall.cmd` to remove the COM edition.

Choose one edition. Both use the same editor. Quick mode works with the included libraries. Full LaTeX requires Tectonic and Poppler as described under [Standalone Word template setup](#standalone-word-template-setup).

## Try an equation

On the **Iguana LaTeX** tab, choose **New Formula**, paste the following expression, and click **Generate Preview**. Click **Insert** or press **Ctrl + Enter** to place it at the cursor.

```tex
\frac{-b \pm \sqrt{b^2-4ac}}{2a}
```

Select the image and choose **Edit Formula** to change the expression, then click **Update**. **Copy LaTeX** copies its source to the clipboard.

Word stores the source in the image's alternative text. Keep the picture inline and preserve that text if you want to edit it later. Readers can see the PNG in a DOCX file without installing the add-in.

## Choose a math font

1. Choose **Iguana LaTeX → New Formula**, or select the equation image in Word and choose **Edit Formula**.
2. Clear **Quick mode**. Choose a **Font** next to **Size (pt)**. Changing the font previews the current formula. After changing the code, click **Generate Preview**.
3. Click **Insert** or **Update**, or press **Ctrl + Enter**. To reuse the selected font for new equations, click **Set as default** before you confirm. Both editions share that preference for your Windows account.

![Iguana LaTeX 2.6 editor with STIX Two Math selected and an RMS voltage formula in the preview](Font-selector.png)

The same expression is shown below in all six fonts. **Computer Modern** is the original default. Select it and click **Set as default** to restore the original behavior.

![Comparison of Computer Modern, Cambria Math, TeX Gyre Termes Math, TeX Gyre Pagella Math, STIX Two Math and Fira Math](Math-fonts.png)

**What travels with the equation?** Word stores the original source in the picture’s alternative text and the font name in its title, for example `LaTeX - STIX Two Math`. Keep both when copying the picture. Use Word’s normal paste and move the whole table to include the number. A saved default only affects new equations. Opening a document leaves its images untouched. For an equation without a recorded font, the editor uses Computer Modern and respects any font commands already in the source.

**Rendering requirements.** Quick mode uses a fixed font. The six choices are available in full LaTeX mode. Tectonic may download packages and fonts the first time you use them. To regenerate a Cambria Math equation, the computer needs Cambria Math installed. The image remains visible without it. The editor applies the selected math font when compiling a temporary document. It keeps the source you typed and leaves the Word text and equation number in their original styles. For a custom preamble that already manages fonts, select Computer Modern to avoid adding a font override.

**Em português** · Desmarque **Quick mode**, escolha a fonte em **Font** e confira a prévia. Use **Ctrl + Enter** para inserir ou atualizar a equação. **Set as default** define a fonte das novas equações no COM e no VBA. Para editar uma equação numerada, selecione a imagem na célula central e clique em **Edit Formula**. As equações existentes mantêm sua própria fonte.

### Font and reference tests in Word for Windows

Both ends used Iguana LaTeX 2.6. Each test created a numbered equation, saved and reopened the document, edited the formula with the other edition and checked the font, original LaTeX and both clickable cross-references after renumbering to **(12)** and reopening the file.

| Math font | COM → VBA | VBA → COM |
| --- | --- | --- |
| Computer Modern | Passed | Passed |
| Cambria Math | Passed | Passed |
| TeX Gyre Termes Math | Passed | Passed |
| TeX Gyre Pagella Math | Passed | Passed |
| STIX Two Math | Passed | Passed |
| Fira Math | Passed | Passed |

All 12 transfers passed. Ten additional edits passed on copies of older documents. COM and VBA 2.6 each edited equations from COM and VBA 2.4 and 2.5, plus a Quick mode example. The original bookmarks and references still worked. Use 2.6 on both computers to retain the selected font after editing. Older editors may discard the font choice when regenerating a picture.


## Draw a circuit

Leave **Quick mode** unchecked. Paste the following code into **New Formula** or click **Circuit Example** for a similar starting point.

```tex
\usepackage[american]{circuitikz}
\begin{circuitikz}
  \draw (0,0) to[battery,l=$V$] (0,3)
    to[R,l=$R$] (4,3)
    to[C,l=$C$] (4,0) -- (0,0);
\end{circuitikz}
```

![Rendered circuit with a voltage source, resistor and capacitor](Circuito.png)

For a custom preamble, paste a complete, self-contained LaTeX document that produces a single page. Set the font size inside the document when supplying your own document class.

## Number and cite an equation

1. In Word, select the equation image in the main document and click **Iguana LaTeX → Number Equation**. Give it a unique ID such as `eq:energy`. You can also use the command on an existing inline picture.
2. Place the cursor in your sentence and choose **Cross-reference**. In COM select the equation. In VBA enter its ID or its current number. Word inserts a linked reference such as **(12)**.
3. To change the math, select the **image in the middle cell** and click **Edit Formula**. You can also drag a corner handle. The number follows the height of the row.
4. When moving an equation, move its entire table. Select the document body and press **F9** to refresh the fields. Repeat if a reference appears before its target.

![A matrix with its number vertically centered at the right margin, rendered in Word](Equation-alignment.png)

### How the alignment works

Word places a numbered display equation in a borderless table with one row and three cells. The empty left cell balances the equally wide number cell on the right. This keeps the image centered in the text column. All three cells align vertically to the middle. The row grows with the image and stays together across page breaks. Word's **View Gridlines** can show dotted guides while editing. They do not print.

The equation number uses `SEQ IguanaEq`. The bookmark covers just the parenthesized number, and `REF` links to it. Choose unnumbered LaTeX such as `equation*` to avoid including a second number in the image. The four Python Figures counters remain independent.

**Older documents** · Opening a document leaves existing equations alone. Select a numbered image and click **Number Equation** again to convert the old layout without retyping its ID or rerendering the equation. Confirming an edit also converts the selected numbered equation. The add-in recognizes the previous right-hand tabs, the older two-space separator and numbers previously placed on the left. Repeating the command on a 2.5 row refreshes its layout without adding another number. An unnumbered inline equation stays inline until you request a number.

**Inside an existing user table** · The add-in keeps the original cells and uses the earlier tab layout there. Use an ordinary paragraph outside the table if you want automatic vertical centering.

**Em português** · Selecione a imagem e clique em **Number Equation** para numerar ou atualizar uma equação antiga. O Word centraliza a equação e alinha o número à direita, na metade da altura da linha. Use **Cross-reference** para citar e **Edit Formula** para alterar a expressão. Ao mover a equação, leve a tabela inteira.

### Earlier numbering tests with Iguana LaTeX 2.5

| Created with | Edited in COM 2.5 | Edited in VBA 2.5 |
| --- | --- | --- |
| COM 2.4 | Passed | Passed |
| VBA 2.4 | Passed | Passed |
| COM 2.5 | Passed | Passed |
| VBA 2.5 | Passed | Passed |

The eight automated tests opened a saved equation, read its embedded LaTeX, replaced it with a matrix, repeated the numbering command and enlarged the image. Each file retained one sequence field, a two-digit number and two linked references after saving and reopening. The tests checked all 16 references. In the Word PDF exports the centers of the number and image differed by less than 0.5 mm for this example. Actual spacing depends on the document font and image margins.

Separate tests covered the [RC tutorial document](examples/rc-circuit/RC-example.docx), a number at the left, the two-space layout, consecutive equations and equations inside user tables in both editions. Tests called COM commands and VBA macros directly. They did not simulate ribbon clicks.

## Standalone Word template setup

The add-in was tested with 64-bit Microsoft Word for Windows. It uses the .NET Framework desktop editor. The interface is in English.

With the combined installer, the optional template is at `%LOCALAPPDATA%\OfficeScienceSuite\Iguana\IguanaLaTeX.dotm`. The installer enables COM. To use VBA instead, disable Iguana LaTeX under **COM Add-ins** before loading the template. For the standalone download, extract the template package to a permanent folder and keep the `bin` folder beside `IguanaLaTeX.dotm`.

1. Open **File → Options → Add-ins** in Word.
2. Under **Manage**, choose **Word Add-ins** or **Templates**, then **Go**.
3. Under **Global templates and add-ins**, click **Add**, select `IguanaLaTeX.dotm`, check its box, and confirm.
4. Open the **Iguana LaTeX** tab. If the COM edition is already connected, the template hides its duplicate tab.

The template contains unsigned VBA macros and uses an external editor. Follow your organization's macro policy and use only trusted packages and LaTeX input.

| Rendering mode | Requirements | Best for |
| --- | --- | --- |
| Quick mode | [WpfMath](https://www.nuget.org/packages/WpfMath/0.13.1) included with the editor | Offline rendering of supported math expressions |
| Full LaTeX | [Tectonic](https://tectonic-typesetting.github.io/) and [Poppler](https://poppler.freedesktop.org/) | LaTeX packages, TikZ, CircuitikZ, and single-page documents |

For full LaTeX, put `tectonic.exe`, `pdfinfo.exe`, and `pdftoppm.exe` on the Windows PATH or list their absolute paths in `tools.txt` beside `Editor.exe`, one per line. Tectonic may need internet access to download packages on first use.

## Build and test

Run the following from the repository root on Windows with .NET Framework 4.8 and 64-bit desktop Word.

1. Run `.\Build.ps1` in PowerShell to compile the editor, COM add-in, and test program. The WpfMath assemblies and their [MIT license](bin/LICENSE.txt) are in `bin`.
2. For the template, run `.\BuildTemplate.ps1` to add the English ribbon to `EnglishBase.dotm` and generate `IguanaLaTeX.dotm`. The base already contains the compiled VBA project. If you edit [IguanaTemplate.bas](IguanaTemplate.bas), replace the corresponding module in the base template using Word's VBA editor and save it before rebuilding.
3. To run the COM integration test, install the COM edition, configure the full LaTeX tools, and run `.\TestWord.exe`. It creates a temporary document and checks rendering, saved source, alignment, numbering, and cross-references.
4. Run `.\TestFonts.ps1` with the full LaTeX tools available. To test a combined installation, use `.\TestFonts.ps1 -Editor "$env:LOCALAPPDATA\OfficeScienceSuite\Iguana\Editor.exe"`. The script checks all six outputs, source preservation, legacy equations, a custom preamble, Quick mode and fallback behavior.

The repository includes [a CircuitikZ snippet](Circuito.tex) and [a complete LaTeX example](demo.tex). The files in `downloads` are prebuilt packages. Rebuilding from source updates the working files, not those archives.
