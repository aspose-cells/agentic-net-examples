// Title: Move a range with formulas from Sheet1 to Sheet2 and refresh external workbook links using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move range with formulas to another worksheet | How to update external workbook links after moving cells in Aspose.Cells | Copy cells preserving external references with Aspose.Cells .NET | Recalculate formulas after transferring a range between sheets in Aspose.Cells | Clear original range after moving cells using Aspose.Cells C# example
// Tags: move range with formulas Aspose.Cells | update linked data source external workbook Aspose.Cells | copy cells preserving external references C# | clear source range after move Aspose.Cells | recalculate workbook formulas Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace MoveRangeWithFormulas
{
    // This C# example creates an external workbook, builds a main workbook with Sheet1 and Sheet2, adds values and formulas (including an external reference) on Sheet1, copies cells A1:C1 to Sheet2 while preserving formulas, clears the original cells, loads the external workbook and calls UpdateLinkedDataSource to refresh the external link, recalculates all formulas, outputs verification values, and saves the main workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare file paths
                string outputDir = Directory.GetCurrentDirectory();
                string externalPath = Path.Combine(outputDir, "ExternalWorkbook.xlsx");
                string mainPath = Path.Combine(outputDir, "MainWorkbook.xlsx");

                // -----------------------------------------------------------------
                // Step 1: Create an external workbook that will be referenced
                // -----------------------------------------------------------------
                Workbook externalWb = new Workbook();
                Worksheet externalSheet = externalWb.Worksheets[0];
                externalSheet.Name = "Data";
                externalSheet.Cells["A1"].PutValue(999); // Value to be referenced
                externalWb.Save(externalPath, SaveFormat.Xlsx);
                Console.WriteLine($"External workbook created at: {externalPath}");

                // -----------------------------------------------------------------
                // Step 2: Create the main workbook with Sheet1 and Sheet2
                // -----------------------------------------------------------------
                Workbook mainWb = new Workbook();
                Worksheet sheet1 = mainWb.Worksheets[0];
                sheet1.Name = "Sheet1";
                Worksheet sheet2 = mainWb.Worksheets.Add("Sheet2");

                // Populate Sheet1 with data and formulas
                sheet1.Cells["A1"].PutValue(10);
                sheet1.Cells["B1"].PutValue(20);
                // Simple formula that adds A1 and B1
                sheet1.Cells["C1"].Formula = "=A1+B1";

                // Formula that references the external workbook
                sheet1.Cells["D1"].Formula = $"='[{Path.GetFileName(externalPath)}]Data'!A1";

                Console.WriteLine("Main workbook initial content created.");

                // -----------------------------------------------------------------
                // Step 3: Move the range A1:C1 from Sheet1 to Sheet2 at A1
                // -----------------------------------------------------------------
                // Copy each cell manually (preserves formulas, values, styles)
                for (int col = 0; col < 3; col++)
                {
                    Cell src = sheet1.Cells[0, col];   // Row 0 = A1
                    Cell dest = sheet2.Cells[0, col];
                    dest.Copy(src);
                }

                // Clear the original range (row 0, columns 0‑2)
                sheet1.Cells.ClearRange(0, 0, 1, 3);

                Console.WriteLine("Range A1:C1 moved from Sheet1 to Sheet2.");

                // -----------------------------------------------------------------
                // Step 4: Update external links so that the reference to ExternalWorkbook.xlsx is refreshed
                // -----------------------------------------------------------------
                if (File.Exists(externalPath))
                {
                    // Load the external workbook again (ensuring FileName is set for matching)
                    Workbook externalForUpdate = new Workbook(externalPath);
                    externalForUpdate.FileName = externalPath;

                    // Update linked data sources in the main workbook
                    mainWb.UpdateLinkedDataSource(new Workbook[] { externalForUpdate });
                    Console.WriteLine("External links updated.");
                }
                else
                {
                    Console.WriteLine("External workbook not found; skipping link update.");
                }

                // -----------------------------------------------------------------
                // Step 5: Recalculate formulas in the main workbook
                // -----------------------------------------------------------------
                mainWb.CalculateFormula();
                Console.WriteLine("Formulas recalculated.");

                // -----------------------------------------------------------------
                // Step 6: Output some results to verify correct behavior
                // -----------------------------------------------------------------
                Console.WriteLine($"Sheet2!A1 (was Sheet1!A1): {sheet2.Cells["A1"].Value}");
                Console.WriteLine($"Sheet2!B1 (was Sheet1!B1): {sheet2.Cells["B1"].Value}");
                Console.WriteLine($"Sheet2!C1 (formula =A1+B1): {sheet2.Cells["C1"].Value}");
                Console.WriteLine($"Sheet1!D1 (external reference): {sheet1.Cells["D1"].Value}");

                // -----------------------------------------------------------------
                // Step 7: Save the main workbook
                // -----------------------------------------------------------------
                mainWb.Save(mainPath, SaveFormat.Xlsx);
                Console.WriteLine($"Main workbook saved at: {mainPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
