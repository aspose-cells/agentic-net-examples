// Title: Collapse all row field PivotItems in an Excel PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: how to collapse all pivot items in an Excel pivot table with Aspose.Cells C# | Aspose.Cells C# code to hide detail rows of each PivotItem | programmatically refresh and recalculate a pivot table after collapsing items using Aspose.Cells | saving a modified workbook after pivot table changes in .NET | example of iterating pivot row fields and collapsing items with Aspose.Cells
// Tags: collapse pivot items Aspose.Cells | set IsDetailHidden Aspose.Cells | iterate pivot row fields Aspose.Cells | refresh pivot cache Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace CollapsePivotItemsDemo
{
    // The sample loads an existing Excel workbook, locates the first pivot table, iterates through each row field and its PivotItems, sets the IsDetailHidden flag to true to collapse every item, refreshes and recalculates the pivot table, and saves the updated workbook as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook that contains the pivot table.
                Workbook workbook = new Workbook(inputPath);

                // Assume the pivot table is on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure that the worksheet actually contains at least one pivot table.
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found on the first worksheet.");
                    return;
                }

                // Get the first pivot table (you can modify this to target a specific pivot table by name or index).
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Iterate through all row fields of the pivot table.
                foreach (PivotField rowField in pivotTable.RowFields)
                {
                    // Iterate through each pivot item in the current row field.
                    foreach (PivotItem item in rowField.PivotItems)
                    {
                        try
                        {
                            // Collapse the item by hiding its detail rows.
                            item.IsDetailHidden = true;
                            Console.WriteLine($"Collapsed PivotItem: {item.Name}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to collapse item '{item.Name}': {ex.Message}");
                        }
                    }
                }

                // Refresh the pivot cache and recalculate the pivot table.
                try
                {
                    pivotTable.RefreshData();   // Correct method to refresh pivot data.
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error refreshing pivot data: {ex.Message}");
                }

                try
                {
                    pivotTable.CalculateData();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error calculating pivot data: {ex.Message}");
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
