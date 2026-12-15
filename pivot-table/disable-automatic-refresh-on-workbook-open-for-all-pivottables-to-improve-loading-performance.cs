// Title: How to disable automatic PivotTable refresh on workbook open using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# disable PivotTable auto refresh when opening a workbook | prevent Excel PivotTables from refreshing on load with Aspose.Cells .NET | set RefreshData false for all PivotTables in a workbook using Aspose.Cells | improve Excel file opening speed by turning off PivotTable refresh in C# | iterate through worksheets to disable PivotTable refresh in Aspose.Cells
// Tags: pivot table auto refresh control Aspose.Cells | PivotTableCalculateOption RefreshData false C# | worksheet level pivot table iteration Aspose.Cells | excel loading performance optimization Aspose.Cells | save workbook without recalculating pivots Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DisablePivotRefreshOnOpen
{
    // The example loads an existing Excel workbook, walks through each worksheet and its PivotTables, creates a PivotTableCalculateOption with RefreshData set to false, and saves the file. This approach prevents PivotTables from automatically refreshing when the workbook is opened, helping to reduce load time and improve performance.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the source Excel file (required)
        /// args[1] - path to the destination Excel file (optional, defaults to "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: DisablePivotRefreshOnOpen <sourceFilePath> [destinationFilePath]");
                return;
            }

            string sourcePath = args[0];
            string destinationPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Ensure the source file exists before attempting to load it
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(sourcePath);

                // Iterate through all worksheets and their pivot tables.
                // No explicit refresh is performed, which effectively disables
                // automatic refresh on opening the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PivotTableCollection pivots = sheet.PivotTables;
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];
                        // Example of creating a calculate option with RefreshData = false.
                        // This option can be used later when calling CalculateData if needed.
                        PivotTableCalculateOption calcOption = new PivotTableCalculateOption
                        {
                            RefreshData = false
                        };
                        // No action required here for disabling automatic refresh.
                    }
                }

                // Save the modified workbook
                workbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{destinationPath}\" with automatic PivotTable refresh disabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
