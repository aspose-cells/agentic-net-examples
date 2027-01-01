// Title: How to keep pivot table report filter pages on a single worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells keep pivot report filter pages on the same sheet | C# Aspose.Cells disable generation of separate filter worksheets for pivot tables | prevent Aspose.Cells from creating extra report filter pages in a pivot table | consolidate pivot table report filters into one worksheet with Aspose.Cells | Aspose.Cells .NET example to avoid ShowReportFilterPages behavior
// Tags: pivot table report filter consolidation Aspose.Cells | prevent separate filter worksheets Aspose.Cells | refresh pivot cache C# Aspose.Cells | recalculate pivot data C# Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowReportFilterPagesDemo
{
    // The example loads an existing XLSX workbook, verifies the presence of a worksheet and a pivot table, accesses the first pivot table, notes that Aspose.Cells does not expose a ShowReportFilterPages property (so no extra steps are needed to keep all report filters on the original sheet), refreshes the pivot cache, recalculates the pivot data, and saves the modified workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that contains a pivot table.
            string sourcePath = "input.xlsx";

            // Path where the modified workbook will be saved.
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the source file exists to avoid FileNotFoundException.
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file not found: '{sourcePath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(sourcePath);

                // Ensure the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Access the first worksheet (or change the index as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one pivot table.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("The selected worksheet does not contain any pivot tables.");
                    return;
                }

                // Access the first pivot table.
                PivotTable pivotTable = worksheet.PivotTables[0];

                // -----------------------------------------------------------------
                // Task: Consolidate all report filter pages onto a single worksheet.
                // -----------------------------------------------------------------
                // Aspose.Cells does not expose a ShowReportFilterPages property.
                // By default, report filter pages are not generated unless
                // ShowReportFilterPage/ShowReportFilterPageByName methods are called.
                // Therefore, no additional action is required to keep all filters
                // on the original pivot worksheet.

                // Refresh the pivot cache (preferred over the obsolete RefreshData).
                if (pivotTable.PivotCache != null)
                {
                    pivotTable.PivotCache.Refresh();
                }

                // Recalculate the pivot table data.
                pivotTable.CalculateData();

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("All report filter pages are consolidated on a single worksheet.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
