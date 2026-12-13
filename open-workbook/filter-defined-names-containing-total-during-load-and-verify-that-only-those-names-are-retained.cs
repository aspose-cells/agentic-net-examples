// Title: Load an Excel workbook with Aspose.Cells for .NET and keep only defined names that contain "Total"
// Common Searches: Aspose.Cells filter defined names by keyword when opening a workbook in C# | C# remove named ranges that do not include "Total" using Aspose.Cells | How to retain only specific defined names while loading an Excel file with Aspose.Cells | Programmatically delete unwanted defined names in a workbook with Aspose.Cells .NET | Load Excel workbook and keep only named ranges containing a certain string using Aspose.Cells
// Tags: filter defined names Aspose.Cells C# | retain named ranges by keyword Aspose.Cells | remove unwanted defined names .NET | load workbook with name filtering Aspose.Cells | Excel defined name management Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace DefinedNameFilterDemo
{
    // Demonstrates creating a workbook with several defined names, saving it, loading it back with Aspose.Cells, removing any defined names whose text does not contain the word "Total" (case‑insensitive), and saving the filtered workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string originalPath = "sample.xlsx";
            const string filteredPath = "filtered.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with several defined names
                // ------------------------------------------------------------
                var sourceWorkbook = new Workbook();

                // Add some data so the defined names have a valid reference
                var sheet = sourceWorkbook.Worksheets[0];
                sheet.Cells["A1"].PutValue(100); // TotalSales
                sheet.Cells["B1"].PutValue(80);  // TotalCost
                sheet.Cells["C1"].PutValue(50);  // AveragePrice

                // Add defined names
                int idx1 = sourceWorkbook.Worksheets.Names.Add("TotalSales");
                sourceWorkbook.Worksheets.Names[idx1].RefersTo = "=Sheet1!$A$1";

                int idx2 = sourceWorkbook.Worksheets.Names.Add("TotalCost");
                sourceWorkbook.Worksheets.Names[idx2].RefersTo = "=Sheet1!$B$1";

                int idx3 = sourceWorkbook.Worksheets.Names.Add("AveragePrice");
                sourceWorkbook.Worksheets.Names[idx3].RefersTo = "=Sheet1!$C$1";

                // Save the workbook to disk
                sourceWorkbook.Save(originalPath);
                Console.WriteLine($"Original workbook saved to '{originalPath}'.");
                Console.WriteLine("Defined names in original workbook:");
                foreach (Name n in sourceWorkbook.Worksheets.Names)
                {
                    Console.WriteLine($"- {n.Text} -> {n.RefersTo}");
                }

                // ------------------------------------------------------------
                // 2. Load the workbook from the file (if it exists)
                // ------------------------------------------------------------
                if (!File.Exists(originalPath))
                {
                    Console.WriteLine($"Error: File '{originalPath}' not found.");
                    return;
                }

                var loadedWorkbook = new Workbook(originalPath);
                Console.WriteLine("\nWorkbook loaded successfully.");

                // ------------------------------------------------------------
                // 3. Filter defined names to keep only those containing "Total"
                // ------------------------------------------------------------
                var indicesToRemove = new List<int>();

                for (int i = 0; i < loadedWorkbook.Worksheets.Names.Count; i++)
                {
                    Name definedName = loadedWorkbook.Worksheets.Names[i];
                    if (!definedName.Text.Contains("Total", StringComparison.OrdinalIgnoreCase))
                    {
                        indicesToRemove.Add(i);
                    }
                }

                // Remove unwanted names in reverse order to keep indices valid
                for (int i = indicesToRemove.Count - 1; i >= 0; i--)
                {
                    int removeIdx = indicesToRemove[i];
                    Name toRemove = loadedWorkbook.Worksheets.Names[removeIdx];
                    Console.WriteLine($"Removing defined name: {toRemove.Text}");
                    loadedWorkbook.Worksheets.Names.RemoveAt(removeIdx);
                }

                // ------------------------------------------------------------
                // 4. Verify that only the expected names remain
                // ------------------------------------------------------------
                Console.WriteLine("\nDefined names after filtering:");
                foreach (Name n in loadedWorkbook.Worksheets.Names)
                {
                    Console.WriteLine($"- {n.Text} -> {n.RefersTo}");
                }

                // Save the filtered workbook for inspection
                loadedWorkbook.Save(filteredPath);
                Console.WriteLine($"\nFiltered workbook saved to '{filteredPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
