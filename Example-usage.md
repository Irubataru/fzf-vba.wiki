![fzf-vba example preview](https://raw.githubusercontent.com/Irubataru/img/master/fzf-vba/fzf-vba-preview-animated.gif)

The [example](https://github.com/Irubataru/fzf-vba/tree/master/example) folder
contains a simple program that reads inputs from an Excel table, the pattern
from a cell, and reports the reports of running the fzf algorithm in a text
box, highlighting the matched characters every time either the values or the
pattern is changed.

You can recreate the example by creating a new workbook that has a worksheet
with a table for the values named `ValuesTable`, a table for the pattern named
`PatternTable` and a textbox for the result named `ResultTextbox`. Then
attaching the following `Change` behaviour to the sheet

```vb
Private Sub Worksheet_Change(ByVal Target As Range)
    FzfExample.RefreshOnChange Target
End Sub
```

Alternatively you can [download the example](Files/fzf-vba-example.xlsm).
