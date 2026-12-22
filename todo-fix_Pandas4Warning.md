# TODO: fix Pandas4Warning

.\.venv\Scripts\python.exe .\xlsx_compare.py
File1: K:\Dropbox\Work\godsdev-github\xlsx-compare\examples\a.xlsx
File2: K:\Dropbox\Work\godsdev-github\xlsx-compare\examples\b.xlsx
... workbook1 loaded, now loading workbook2
... Preparing Excel writer
... Excel writer prepared
Processing sheet: OnlyA
[ONLY] ... only in file1
Processing sheet: OnlyB
[ONLY] ... only in file2
Processing sheet: Sheet1
[COMPARE] Comparing sheet: Sheet1
Shape of File1 (Sheet1): (4, 2)
Shape of File2 (Sheet1): (4, 2)
Size rows: 4 cols: 2
5 difference found
... some difference
K:\Dropbox\Work\godsdev-github\xlsx-compare\xlsx_compare.py:254: Pandas4Warning: Constructing a DataFrame from a list of sequences with mismatched lengths is deprecated and will raise in a future version. The shorter sequences are currently padded with NaN; make all sequences the same length before constructing instead.
comparison_df = pd.DataFrame(
Comparison completed. Output saved as 'K:\Dropbox\Work\godsdev-github\xlsx-compare\examples\new.xlsx'.
