// Title: Find Excel formulas that reference a specific named range using Aspose.Cells in C#
// Common Searches: how to locate formulas that reference a named range with Aspose.Cells in C# | search Excel workbook for cells containing a named range reference using Aspose.Cells | C# code to detect formulas that use a particular named range in an .xlsx file | Aspose.Cells iterate used cells to find formulas referencing MyRange | identify named range usage in Excel formulas with Aspose.Cells library
// Tags: Aspose.Cells formula search by named range | C# locate Excel formulas referencing a named range | Aspose.Cells iterate used cells for formula detection | Excel named range reference detection using Aspose | C# find formulas referencing specific range in .xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace FindFormulasReferencingNamedRange
{
    // The example creates or loads an Excel workbook, defines a named range called "MyRange", adds several formulas that reference this range, and then iterates over all used cells to identify and output any formulas that contain the named range name.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be processed.
            // If the file does not exist we create a sample workbook with a named range and formulas.
            string workbookPath = "sample.xlsx";

            Workbook workbook = null;

            try
            {
                if (!File.Exists(workbookPath))
                {
                    // -------------------- Create sample workbook --------------------
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate some data that will be part of the named range.
                    sheet.Cells["A1"].PutValue(10);
                    sheet.Cells["A2"].PutValue(20);
                    sheet.Cells["A3"].PutValue(30);
                    sheet.Cells["B1"].PutValue(40);
                    sheet.Cells["B2"].PutValue(50);
                    sheet.Cells["B3"].PutValue(60);

                    // Define a named range called "MyRange" that refers to A1:B3.
                    int nameIdx = workbook.Worksheets.Names.Add("MyRange");
                    Name myRange = workbook.Worksheets.Names[nameIdx];
                    myRange.RefersTo = "=Sheet1!$A$1:$B$3";

                    // Add formulas that reference the named range.
                    sheet.Cells["C1"].Formula = "=SUM(MyRange)";
                    sheet.Cells["C2"].Formula = "=AVERAGE(MyRange)";
                    sheet.Cells["C3"].Formula = "=MAX(MyRange)";

                    // Add a formula that does NOT reference the named range (for contrast).
                    sheet.Cells["D1"].Formula = "=SUM(A1:A3)";

                    // Save the workbook so that the rest of the code works on a real file.
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(workbookPath)}'.");
                }
                else
                {
                    // -------------------- Load existing workbook --------------------
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Workbook loaded from '{Path.GetFullPath(workbookPath)}'.");
                }

                // -------------------- Search for formulas referencing the named range --------------------
                Worksheet targetSheet = workbook.Worksheets[0];
                const string rangeNameToFind = "MyRange";
                bool anyFound = false;

                // Iterate through used cells only.
                int maxRow = targetSheet.Cells.MaxDataRow;
                int maxCol = targetSheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = targetSheet.Cells[row, col];
                        if (cell.IsFormula && !string.IsNullOrEmpty(cell.Formula))
                        {
                            if (cell.Formula.IndexOf(rangeNameToFind, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                Console.WriteLine($"Found formula referencing '{rangeNameToFind}' at cell {cell.Name}: {cell.Formula}");
                                anyFound = true;
                            }
                        }
                    }
                }

                if (!anyFound)
                {
                    Console.WriteLine($"No formulas referencing the named range '{rangeNameToFind}' were found.");
                }
            }
            catch (Exception ex)
            {
                // Any unexpected error is reported to the console – we never hide failures.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
