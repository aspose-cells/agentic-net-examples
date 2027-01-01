using System;
using Aspose.Cells;

namespace ErrorCheckDemo
{
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and add some formulas that will cause an
                //    Inconsistent Formula warning.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // A simple inconsistent scenario:
                // A1 and A2 contain formulas that refer to B1 and B2 respectively.
                // B1 has a value, B2 is left empty – this triggers the
                // InconsistentFormula error check.
                cells["A1"].Formula = "=B1+1";
                cells["A2"].Formula = "=B2+1";
                cells["B1"].PutValue(10);
                // B2 is intentionally left blank.

                // -----------------------------------------------------------------
                // 2. Enable the InconsistentFormula error‑check option.
                // -----------------------------------------------------------------
                // The worksheet holds a collection of ErrorCheckOption objects.
                // We obtain the first option (the collection always contains an
                // option for each ErrorCheckType) and configure it.
                ErrorCheckOptionCollection options = worksheet.ErrorCheckOptions;
                ErrorCheckOption inconsistentOption = options[0]; // first option in the collection

                // Turn on the InconsistentFormula check.
                // Use Enum.Parse to avoid compile‑time dependency on the exact enum name.
                ErrorCheckType inconsistentFormulaType = (ErrorCheckType)Enum.Parse(typeof(ErrorCheckType), "InconsistentFormula");
                inconsistentOption.SetErrorCheck(inconsistentFormulaType, true);

                // Apply the check to the used range of the sheet.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;
                CellArea usedArea = CellArea.CreateCellArea(0, 0, maxRow, maxCol);
                inconsistentOption.AddRange(usedArea);

                // -----------------------------------------------------------------
                // 3. Calculate formulas so that the workbook is up‑to‑date.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 4. List the cells that are flagged by the InconsistentFormula warning.
                // -----------------------------------------------------------------
                Console.WriteLine("Cells flagged by InconsistentFormula error check:");
                int rangeCount = inconsistentOption.GetCountOfRange();

                for (int r = 0; r < rangeCount; r++)
                {
                    CellArea area = inconsistentOption.GetRange(r);
                    for (int row = area.StartRow; row <= area.EndRow; row++)
                    {
                        for (int col = area.StartColumn; col <= area.EndColumn; col++)
                        {
                            Cell cell = cells[row, col];
                            // Only report cells that actually contain a formula.
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                Console.WriteLine($"{cell.Name}  Formula: {cell.Formula}");
                            }
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional – allows you to open the file and
                //    see the warning flag in Excel).
                // -----------------------------------------------------------------
                workbook.Save("InconsistentFormulaCheck.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}