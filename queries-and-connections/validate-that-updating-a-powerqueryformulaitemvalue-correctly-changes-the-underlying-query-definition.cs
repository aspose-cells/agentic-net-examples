// Title: How to verify that changing PowerQueryFormulaItem.Value updates the Power Query M code in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells modify PowerQueryFormulaItem value and view updated M code | validate Power Query formula changes after editing PowerQueryFormulaItem in .NET | Aspose.Cells DataMashup edit parameter value programmatically | how to persist Power Query parameter modifications with Aspose.Cells | compare original and modified Power Query formula text using Aspose.Cells C# | detect if PowerQueryFormulaItem changes affect workbook query definition
// Tags: update PowerQueryFormulaItem value Aspose.Cells | validate query definition after PowerQueryFormulaItem edit | DataMashup manipulation Aspose.Cells C# | persist Power Query changes Excel Aspose.Cells | compare original and updated Power Query M code

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace PowerQueryFormulaItemValidation
{
    // The example loads an Excel workbook, accesses its DataMashup, iterates through each PowerQueryFormula, and for items of type Parameter, Literal, or Unknown appends a "_Modified" suffix to the PowerQueryFormulaItem.Value. It then re‑generates the formula text to confirm the underlying M code reflects the change and saves the workbook with the modifications.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains Power Query formulas.
            // Adjust the file name as needed; the file must exist in the same folder as the executable.
            const string workbookPath = "PowerQuerySample.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The workbook \"{workbookPath}\" was not found.");
                Console.WriteLine("Please place a workbook that contains at least one Power Query formula in the application directory.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                DataMashup mashup = workbook.DataMashup;

                if (mashup == null || mashup.PowerQueryFormulas == null || mashup.PowerQueryFormulas.Count == 0)
                {
                    Console.WriteLine("No Power Query formulas were found in the workbook.");
                    return;
                }

                bool anyItemModified = false;

                // Iterate through each Power Query formula.
                foreach (PowerQueryFormula formula in mashup.PowerQueryFormulas)
                {
                    // Capture the original textual representation of the formula.
                    // The PowerQueryFormula class does not expose a direct string property in the reference,
                    // but its ToString() method returns the underlying M code.
                    string originalFormulaText = formula.ToString();

                    Console.WriteLine($"--- Processing Formula: {formula.Name} ---");
                    Console.WriteLine("Original Formula Text:");
                    Console.WriteLine(originalFormulaText);
                    Console.WriteLine();

                    // Iterate through each item of the formula.
                    foreach (PowerQueryFormulaItem item in formula.PowerQueryFormulaItems)
                    {
                        Console.WriteLine($"Item Name: {item.Name}");
                        Console.WriteLine($"Item Type: {item.ItemType}");
                        Console.WriteLine($"Original Value: {item.Value}");

                        // Decide on a deterministic modification based on the item type.
                        // For literals and parameters we will append a suffix; for functions we leave unchanged.
                        string modifiedValue = item.Value;

                        if (item.ItemType == PowerQueryFormulaItemType.Parameter ||
                            item.ItemType == PowerQueryFormulaItemType.Literal ||
                            item.ItemType == PowerQueryFormulaItemType.Unknown)
                        {
                            // Simple deterministic change: add a suffix "_Modified".
                            modifiedValue = item.Value + "_Modified";
                            item.Value = modifiedValue;
                            Console.WriteLine($"Modified Value: {item.Value}");
                            anyItemModified = true;
                        }
                        else
                        {
                            Console.WriteLine("Item type does not require modification.");
                        }

                        Console.WriteLine();
                    }

                    // After all items have been potentially modified, retrieve the formula text again.
                    string updatedFormulaText = formula.ToString();

                    // Validate that the underlying definition reflects the change.
                    if (anyItemModified)
                    {
                        if (!originalFormulaText.Equals(updatedFormulaText, StringComparison.Ordinal))
                        {
                            Console.WriteLine("SUCCESS: The underlying query definition was updated.");
                        }
                        else
                        {
                            Console.WriteLine("FAILURE: The underlying query definition did NOT change despite item modifications.");
                        }
                    }
                    else
                    {
                        Console.WriteLine("No modifiable items were found in this formula.");
                    }

                    Console.WriteLine("Updated Formula Text:");
                    Console.WriteLine(updatedFormulaText);
                    Console.WriteLine(new string('-', 60));
                }

                // Save the workbook to a new file to persist the changes.
                string outputPath = "PowerQuerySample_Modified.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with modifications to \"{outputPath}\".");

                if (!anyItemModified)
                {
                    Console.WriteLine("Note: No PowerQueryFormulaItem values were changed because none matched the criteria.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
