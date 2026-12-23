using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsSubtotalDemo
{
    // Custom globalization settings that localize the total name for the Sum function.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Override the method that provides the total name for a given consolidation function.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            // For Sum we return a Russian word for "Total". Other functions fall back to default.
            if (functionType == ConsolidationFunction.Sum)
                return "Итого"; // "Total" in Russian
            return base.GetTotalName(functionType);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Assign the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Populate sample data.
                // Header
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");

                // Data rows
                string[] products = { "Apple", "Banana", "Orange", "Grape" };
                int[] quantities = { 10, 20, 15, 12 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 1, 0].PutValue(products[i]);      // Column A
                    cells[i + 1, 1].PutValue(quantities[i]);   // Column B
                }

                // Determine the range that contains the data (excluding header).
                int startRow = 1; // Row index of first data row (0‑based)
                int endRow = startRow + products.Length - 1;

                // Add a subtotal row that sums the Quantity column (column index 1).
                // Use the overload that requires a CellArea and optional pageBreaks.
                CellArea dataArea = new CellArea
                {
                    StartRow = startRow,
                    EndRow = endRow,
                    StartColumn = 0,
                    EndColumn = 1
                };
                // Parameters: range, column (group by – 0 means no grouping), function,
                // pageBreaks (null for none), replaceExisting, useAutoFormat, useSubtotalFunction
                cells.Subtotal(dataArea, 0, ConsolidationFunction.Sum, null, true, false, false);

                // Recalculate formulas (subtotal inserts a formula for the sum).
                workbook.CalculateFormula();

                // Locate the subtotal row that was added. Aspose.Cells inserts it after the last data row.
                int subtotalRowIndex = endRow + 1;

                // Retrieve and display the localized total label and the calculated sum.
                string totalLabel = cells[subtotalRowIndex, 0].StringValue; // Should be "Итого"
                string totalValue = cells[subtotalRowIndex, 1].StringValue; // Sum of quantities

                Console.WriteLine($"Localized total label: {totalLabel}");
                Console.WriteLine($"Calculated total value: {totalValue}");

                // Verify that the label matches the expected localized string.
                if (totalLabel != "Итого")
                {
                    Console.WriteLine("Warning: The total label was not localized as expected.");
                }
                else
                {
                    Console.WriteLine("Success: The total label is correctly localized.");
                }

                // Save the workbook to a file.
                string outputPath = "SubtotalDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}