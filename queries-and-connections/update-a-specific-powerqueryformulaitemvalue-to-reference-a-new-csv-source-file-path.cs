// Title: Update Power Query CSV source path in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: asp.net change Power Query CSV source file path with Aspose.Cells | C# program to modify PowerQueryFormulaItem source reference to a new CSV | how to edit DataMashup Power Query formula items for CSV file in Aspose.Cells | replace Excel Power Query CSV source path using Aspose.Cells library | update Power Query source path in existing workbook via C#
// Tags: PowerQueryFormulaItem source path update | Aspose.Cells modify DataMashup CSV reference | C# edit Power Query formula items | Excel workbook Power Query source replacement | Aspose.Cells CSV source path programming

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace UpdatePowerQueryCsvSource
{
    // Loads an Excel workbook, accesses its DataMashup, iterates through PowerQueryFormulas and their items, finds the "Source" item or any value ending with ".csv", replaces the value with the new CSV file path wrapped in quotes, and saves the workbook to the specified output location.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: UpdatePowerQueryCsvSource <sourceWorkbookPath> <newCsvPath> <outputWorkbookPath>");
                return;
            }

            string sourceWorkbookPath = args[0];
            string newCsvPath = args[1];
            string outputWorkbookPath = args[2];

            if (!File.Exists(sourceWorkbookPath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourceWorkbookPath}'.");
                return;
            }

            if (!File.Exists(newCsvPath))
            {
                Console.WriteLine($"Error: New CSV file not found at '{newCsvPath}'.");
                return;
            }

            try
            {
                // Load the workbook that contains Power Query formulas
                Workbook workbook = new Workbook(sourceWorkbookPath);

                // Access the DataMashup object which holds all Power Query formulas
                DataMashup mashup = workbook.DataMashup;

                bool anyItemUpdated = false;

                // Iterate through each PowerQueryFormula in the workbook
                foreach (PowerQueryFormula formula in mashup.PowerQueryFormulas)
                {
                    // Each formula contains a collection of items (parameters, literals, etc.)
                    foreach (PowerQueryFormulaItem item in formula.PowerQueryFormulaItems)
                    {
                        // We are interested in items that represent the source file path.
                        // Typically the item name is "Source" and its value contains the file reference.
                        // Additionally, we check if the current value ends with ".csv" (case‑insensitive).
                        if (string.Equals(item.Name, "Source", StringComparison.OrdinalIgnoreCase) ||
                            (item.Value != null && item.Value.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)))
                        {
                            Console.WriteLine($"Found item to update:");
                            Console.WriteLine($"  Formula Name : {formula.Name}");
                            Console.WriteLine($"  Item Name    : {item.Name}");
                            Console.WriteLine($"  Old Value    : {item.Value}");

                            // Update the value to the new CSV file path.
                            // Power Query expects the path to be wrapped in double quotes.
                            string escapedPath = $"\"{newCsvPath}\"";
                            item.Value = escapedPath;

                            Console.WriteLine($"  New Value    : {item.Value}");
                            anyItemUpdated = true;
                        }
                    }
                }

                if (!anyItemUpdated)
                {
                    Console.WriteLine("No PowerQueryFormulaItem matching a CSV source was found in the workbook.");
                }
                else
                {
                    // Save the modified workbook
                    workbook.Save(outputWorkbookPath);
                    Console.WriteLine($"Workbook saved successfully to '{outputWorkbookPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}
