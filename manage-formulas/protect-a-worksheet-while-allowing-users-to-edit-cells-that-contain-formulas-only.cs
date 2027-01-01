using System;
using System.IO;
using Aspose.Cells;

namespace ProtectWorksheetWithFormulaEdit
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ProtectedFormulas.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate the sheet with sample data and formulas
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].Formula = "=A1+A2";          // Formula cell
                sheet.Cells["B1"].PutValue(5);
                sheet.Cells["B2"].PutValue(15);
                sheet.Cells["B3"].Formula = "=B1*B2";          // Formula cell
                sheet.Cells["C1"].PutValue("Static Text");
                sheet.Cells["C2"].PutValue(100);
                sheet.Cells["C3"].Formula = "=C2/2";           // Formula cell

                // Protect the entire worksheet (all protection types)
                sheet.Protect(ProtectionType.All);

                // Allow editing only for cells that contain formulas
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell != null && cell.IsFormula)
                        {
                            // Add a single‑cell editable range for the formula cell
                            // Use the overload that takes start/end row and column indices
                            sheet.AllowEditRanges.Add($"Formula_{row}_{col}", row, col, row, col);
                        }
                    }
                }

                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the protected workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The worksheet is protected, but cells containing formulas are editable.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}