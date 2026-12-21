// Title: How to limit shared formula rows to 50 using Workbook.Settings.MaxRowsOfSharedFormula in Aspose.Cells for C#
// Common Searches: Aspose.Cells set maximum rows for shared formula to 50 in C# | C# limit shared formula range size with Workbook.Settings.MaxRowsOfSharedFormula | restrict shared formula row count in an Aspose.Cells workbook | handle exception when SetSharedFormula exceeds MaxRowsOfSharedFormula in Aspose.Cells | configure shared formula row limit before saving XLSX with Aspose.Cells .NET
// Tags: Workbook.Settings.MaxRowsOfSharedFormula property | shared formula row limit Aspose.Cells | SetSharedFormula row count restriction C# | Aspose.Cells workbook configuration shared formula | XLSX shared formula limit Aspose.Cells

using System;
using Aspose.Cells;

namespace ConfigureMaxRowsOfSharedFormula
{
    // The example creates a new Workbook, sets Workbook.Settings.MaxRowsOfSharedFormula to 50, and attempts to apply a shared formula across 60 rows using SetSharedFormula. It demonstrates exception handling when the row count exceeds the limit, checks the formula in the last allowed row (row 50) and a row beyond the limit (row 60), and saves the workbook as ConfiguredMaxRowsOfSharedFormula.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Set the maximum number of rows that a shared formula can span to 50
            workbook.Settings.MaxRowsOfSharedFormula = 50;
            Console.WriteLine("MaxRowsOfSharedFormula set to: " + workbook.Settings.MaxRowsOfSharedFormula);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Define a simple formula in A1
            cells["A1"].PutValue(1);

            // Attempt to create a shared formula that spans 60 rows (exceeds the limit)
            // The SetSharedFormula method takes the base formula, total rows, and total columns
            int totalRows = 60; // exceeds the limit of 50
            int totalColumns = 1;

            try
            {
                cells["B1"].SetSharedFormula("=A1", totalRows, totalColumns);
                Console.WriteLine($"Shared formula set for {totalRows} rows.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while setting shared formula: " + ex.Message);
            }

            // Verify the formula in the last row that should be within the limit (row 50)
            int lastAllowedRow = workbook.Settings.MaxRowsOfSharedFormula;
            string cellName = $"B{lastAllowedRow}";
            Console.WriteLine($"Formula in {cellName}: {cells[cellName].Formula}");

            // Verify the formula in a row beyond the limit (row 60) – it should be empty or unchanged
            string beyondLimitCell = $"B{totalRows}";
            Console.WriteLine($"Formula in {beyondLimitCell}: {cells[beyondLimitCell].Formula}");

            // Save the workbook to a file
            string outputPath = "ConfiguredMaxRowsOfSharedFormula.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
