// Title: How to update a Power Query source URL to a cloud storage location in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace Power Query source path with Azure Blob URL | programmatically change Power Query connection URL in an existing .xlsx file using Aspose | update DataMashup PowerQueryFormulaItem source value to a cloud storage URL in .NET | C# code to modify Power Query source URL in an Excel workbook with Aspose.Cells | set new URL for Power Query 'Source' parameter in a workbook via Aspose API
// Tags: Aspose.Cells Power Query source update | DataMashup PowerQueryFormulaItem edit | Excel Power Query connection URL change | C# cloud storage URL for Power Query | modify Power Query source in .xlsx via Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace PowerQuerySourceUpdater
{
    // The sample loads an Excel workbook, accesses its DataMashup to locate Power Query formulas, iterates through each PowerQueryFormulaItem, replaces the value of items named "Source" or "Url" with a provided cloud storage URL, saves the workbook (overwriting or to a new file), and reports the number of updated source items.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source Excel file (must contain Power Query connections).<br/>
        /// args[1] - New cloud storage URL to replace the existing source.<br/>
        /// args[2] - (Optional) Path to save the updated workbook. If omitted, the source file is overwritten.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: PowerQuerySourceUpdater <sourceWorkbookPath> <newSourceUrl> [outputWorkbookPath]");
                return;
            }

            string sourcePath = args[0];
            string newUrl = args[1];
            string outputPath = args.Length >= 3 ? args[2] : sourcePath;

            if (!System.IO.File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: File not found - {sourcePath}");
                return;
            }

            try
            {
                // Load the workbook that contains Power Query formulas
                Workbook workbook = new Workbook(sourcePath);

                // Access the DataMashup object which holds Power Query information
                DataMashup mashup = workbook.DataMashup;
                if (mashup == null || mashup.PowerQueryFormulas == null || mashup.PowerQueryFormulas.Count == 0)
                {
                    Console.WriteLine("No Power Query formulas were found in the workbook.");
                }
                else
                {
                    int updatedCount = 0;

                    // Iterate through each Power Query formula
                    foreach (PowerQueryFormula formula in mashup.PowerQueryFormulas)
                    {
                        // Each formula contains a collection of items (functions, parameters, literals, etc.)
                        foreach (PowerQueryFormulaItem item in formula.PowerQueryFormulaItems)
                        {
                            // The item named "Source" (or sometimes "Url") typically holds the data source location.
                            // We check both possibilities to be safe.
                            if (string.Equals(item.Name, "Source", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(item.Name, "Url", StringComparison.OrdinalIgnoreCase))
                            {
                                Console.WriteLine($"Original {item.Name} value: {item.Value}");
                                item.Value = newUrl;
                                Console.WriteLine($"Updated {item.Name} value: {item.Value}");
                                updatedCount++;
                            }
                        }
                    }

                    Console.WriteLine($"{updatedCount} Power Query source item(s) updated.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while updating the Power Query source: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
