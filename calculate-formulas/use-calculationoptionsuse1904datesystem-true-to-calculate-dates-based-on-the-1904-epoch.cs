// Title: Using Aspose.Cells for .NET to calculate Excel formulas with the 1904 date system (C#)
// Common Searches: Aspose.Cells C# enable 1904 date system for formula calculation | How to switch an Excel workbook to the 1904 epoch using Aspose.Cells | Calculate date formulas after setting Workbook.Settings.Date1904 in C# | Add days to a date cell when using the 1904 date system with Aspose.Cells | Retrieve numeric serial values of dates after applying the 1904 date system | Save a workbook after recalculating formulas with the 1904 date system in Aspose.Cells
// Tags: Workbook.Settings.Date1904 usage | 1904 date system formula evaluation | Aspose.Cells date serial number conversion | C# Excel date calculation with 1904 epoch | Aspose.Cells save workbook after date system change

using System;
using Aspose.Cells;

namespace AsposeCells1904DateSystemDemo
{
    // The example creates a new workbook, writes a specific date to cell A1, formats it, sets a formula in B1 to add one day, calculates formulas using the default 1900 date system, then enables the 1904 date system via Workbook.Settings.Date1904, recalculates, prints both display and numeric values for the cells, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 2. Put a concrete date into A1 (January 1, 2020)
                // ------------------------------------------------------------
                DateTime baseDate = new DateTime(2020, 1, 1);
                cells["A1"].PutValue(baseDate);

                // Apply a built‑in date format (Number = 14 -> "m/d/yyyy")
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14;
                cells["A1"].SetStyle(dateStyle);

                // ------------------------------------------------------------
                // 3. In B1 place a formula that adds one day to the date in A1
                // ------------------------------------------------------------
                cells["B1"].Formula = "=A1+1";

                // ------------------------------------------------------------
                // 4. Calculate using the default (1900) date system
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("=== Default 1900 Date System ===");
                PrintCellInfo(cells, "A1");
                PrintCellInfo(cells, "B1");

                // ------------------------------------------------------------
                // 5. Re‑calculate using the 1904 date system
                // ------------------------------------------------------------
                // Enable 1904 date system via workbook settings
                workbook.Settings.Date1904 = true;
                workbook.CalculateFormula();

                Console.WriteLine("\n=== 1904 Date System (Workbook.Settings.Date1904 = true) ===");
                PrintCellInfo(cells, "A1");
                PrintCellInfo(cells, "B1");

                // ------------------------------------------------------------
                // 6. Save the workbook so you can inspect the results in Excel
                // ------------------------------------------------------------
                string outFile = "1904DateSystemDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static void PrintCellInfo(Cells cells, string address)
        {
            try
            {
                Cell cell = cells[address];
                // Formatted value as shown in Excel
                string display = cell.StringValue;
                // Underlying numeric representation (serial number for dates)
                double numeric = cell.DoubleValue;
                // Cell value type (enum)
                CellValueType type = cell.Type;

                Console.WriteLine($"{address}: Display=\"{display}\", Numeric={numeric}, Type={type}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read cell {address}: {ex.Message}");
            }
        }
    }
}
