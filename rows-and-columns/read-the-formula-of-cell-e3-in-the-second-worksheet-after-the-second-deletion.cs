// Title: Read the formula in cell E3 of the second worksheet after deleting the first row and first column with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read formula from a cell after DeleteRow and DeleteColumn | How to get the formula of cell E3 on the second sheet after removing row 1 and column A using Aspose.Cells | Retrieve shifted cell formula after row and column deletions in a .NET workbook with Aspose.Cells | C# Aspose.Cells read cell formula when rows/columns have been deleted | Aspose.Cells get formula of a specific cell after worksheet modifications
// Tags: Aspose.Cells read cell formula after DeleteRow | Aspose.Cells DeleteColumn effect on cell references | C# retrieve formula from second worksheet cell | Aspose.Cells handling shifted cell addresses | Aspose.Cells workbook row column deletion

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaReader
{
    // The example loads (or creates) an Excel workbook, ensures a second worksheet exists, deletes the first row then the first column on that sheet, reads and prints the formula in cell E3 (originally =SUM(A1:D1)), and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook file
            string workbookPath = "sample.xlsx";

            // Ensure a workbook exists. If not, create one with required data.
            if (!File.Exists(workbookPath))
            {
                CreateSampleWorkbook(workbookPath);
                Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(workbookPath)}'.");
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Validate that there are at least two worksheets
            if (workbook.Worksheets.Count < 2)
            {
                Console.WriteLine("The workbook does not contain a second worksheet.");
                return;
            }

            // Access the second worksheet (index 1)
            Worksheet secondSheet = workbook.Worksheets[1];
            Cells cells = secondSheet.Cells;

            // First deletion: delete the first row (row index 0)
            try
            {
                cells.DeleteRow(0);
                Console.WriteLine("First deletion performed: Row 1 removed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during first deletion (row): {ex.Message}");
                return;
            }

            // Second deletion: delete the first column (column index 0)
            try
            {
                cells.DeleteColumn(0);
                Console.WriteLine("Second deletion performed: Column A removed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during second deletion (column): {ex.Message}");
                return;
            }

            // After deletions, read the formula of cell E3
            // Note: Deletions shift cells, but we still address by the literal address "E3"
            Cell targetCell = cells["E3"];
            string formula = targetCell?.Formula;

            if (string.IsNullOrEmpty(formula))
            {
                Console.WriteLine("Cell E3 does not contain a formula after deletions.");
            }
            else
            {
                Console.WriteLine($"Formula in cell E3 (second worksheet) after deletions: {formula}");
            }

            // Optional: Save the modified workbook to verify changes
            string modifiedPath = "modified_sample.xlsx";
            try
            {
                workbook.Save(modifiedPath);
                Console.WriteLine($"Modified workbook saved as '{modifiedPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save modified workbook: {ex.Message}");
            }
        }

        /// <param name="path">File path to save the workbook.</param>
        private static void CreateSampleWorkbook(string path)
        {
            // Create a new workbook with default one worksheet
            Workbook wb = new Workbook();

            // Add a second worksheet
            int secondIndex = wb.Worksheets.Add();
            Worksheet secondSheet = wb.Worksheets[secondIndex];
            secondSheet.Name = "SecondSheet";

            // Populate some data in the second worksheet
            Cells cells = secondSheet.Cells;
            cells["A1"].PutValue(10);
            cells["B1"].PutValue(20);
            cells["C1"].PutValue(30);
            cells["D1"].PutValue(40);

            // Place a formula in E3 that sums A1:D1
            cells["E3"].Formula = "=SUM(A1:D1)";

            // Save the workbook
            wb.Save(path);
        }
    }
}
