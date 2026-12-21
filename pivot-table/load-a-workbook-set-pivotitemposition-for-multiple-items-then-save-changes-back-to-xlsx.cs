// Title: Set PivotItem.Position for multiple items and save the workbook as XLSX with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set pivot item position programmatically | Change order of row field items in a PivotTable using Aspose.Cells | Refresh pivot cache before modifying item positions in Aspose.Cells | Save a modified PivotTable to a new XLSX file with Aspose.Cells .NET | Update multiple PivotItems positions in an existing workbook using Aspose.Cells
// Tags: Aspose.Cells PivotItem.Position | C# reorder pivot row items | Aspose.Cells refresh pivot cache | save workbook as XLSX Aspose.Cells | calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemPositionDemo
{
    // The example loads an Excel workbook, accesses the first worksheet's first PivotTable, refreshes its cache, selects the first row field, and sets new zero‑based positions for two named PivotItems via a helper method. After recalculating the PivotTable, the workbook is saved to a specified XLSX file.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source workbook (e.g., "SourcePivot.xlsx").
        /// args[1] – optional path for the output workbook (default: "ResultPivot.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PivotItemPositionDemo <source.xlsx> [<result.xlsx>]");
                return;
            }

            string sourcePath = args[0];
            string resultPath = args.Length > 1 ? args[1] : "ResultPivot.xlsx";

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(sourcePath);
                Console.WriteLine($"Workbook \"{sourcePath}\" loaded successfully.");

                // Assume the first worksheet contains the PivotTable.
                // Adjust the index if your workbook stores the PivotTable elsewhere.
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No PivotTables found in the first worksheet.");
                    return;
                }

                // Get the first PivotTable
                PivotTable pivotTable = worksheet.PivotTables[0];
                Console.WriteLine($"PivotTable \"{pivotTable.Name}\" found.");

                // Refresh data to ensure the PivotCache is up‑to‑date before manipulating items
                pivotTable.RefreshData();

                // Choose a field to work with – typically a Row field.
                // Here we use the first Row field; change the index if needed.
                if (pivotTable.RowFields.Count == 0)
                {
                    Console.WriteLine("The PivotTable does not contain any Row fields.");
                    return;
                }

                PivotField rowField = pivotTable.RowFields[0];
                Console.WriteLine($"Working with Row field \"{rowField.Name}\".");

                // Access the collection of PivotItems for the selected field
                PivotItemCollection items = rowField.PivotItems;
                Console.WriteLine($"Pivot field contains {items.Count} items.");

                // Example: set the Position of two specific items.
                // Replace the item names with those that actually exist in your source data.
                // If an item name does not exist, the indexer will throw an exception,
                // which we catch and report.
                SetItemPosition(items, "ItemA", 1);
                SetItemPosition(items, "ItemB", 2);

                // After changing positions, recalculate the PivotTable to reflect the new order.
                pivotTable.CalculateData();

                // Save the modified workbook
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully as \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Helper method that sets the Position property of a PivotItem identified by name.
        /// If the item does not exist, a warning is printed and the method returns silently.
        /// </summary>
        /// <param name="collection">The PivotItemCollection to search.</param>
        /// <param name="itemName">The exact name of the PivotItem.</param>
        /// <param name="newPosition">The desired zero‑based position index.</param>
        private static void SetItemPosition(PivotItemCollection collection, string itemName, int newPosition)
        {
            try
            {
                // Access by name – the collection provides an indexer that accepts a string.
                PivotItem item = collection[itemName];
                Console.WriteLine($"Setting Position of item \"{itemName}\" from {item.Position} to {newPosition}.");
                item.Position = newPosition;
            }
            catch (ArgumentException)
            {
                // The item name was not found in the collection.
                Console.WriteLine($"Warning: PivotItem \"{itemName}\" not found. Skipping position change.");
            }
            catch (Exception ex)
            {
                // Any other unexpected error.
                Console.WriteLine($"Error while setting position for \"{itemName}\": {ex.Message}");
            }
        }
    }
}
