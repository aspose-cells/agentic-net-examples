using System;
using Aspose.Cells;

namespace AddSubtotalExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to save the resulting workbook
            string outputPath = "Subtotal_Var_ColumnI.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Data";

            // ------------------------------------------------------------
            // Populate sample data
            // ------------------------------------------------------------
            // Header row
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["I1"].PutValue("Amount");

            // Sample categories and numeric values in column I
            string[] categories = { "Alpha", "Alpha", "Beta", "Beta", "Gamma", "Gamma", "Alpha", "Beta", "Gamma", "Alpha" };
            double[] amounts = { 120.5, 85.3, 200.0, 150.2, 95.0, 110.7, 130.4, 175.6, 80.9, 140.0 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2
                worksheet.Cells[row, 0].PutValue(categories[i]); // Column A (index 0)
                worksheet.Cells[row, 8].PutValue(amounts[i]);   // Column I (index 8)
            }

            // ------------------------------------------------------------
            // Define the range that contains the data (A1:I11)
            // ------------------------------------------------------------
            CellArea dataArea = CellArea.CreateCellArea("A1", $"I{categories.Length + 1}");

            // ------------------------------------------------------------
            // Add subtotals
            // ------------------------------------------------------------
            // Group by the first column (Category) -> column index 0
            // Use Var (variance) function on column I -> column index 8
            // Replace existing subtotals: true
            // Insert page breaks between groups: true
            // Place summary rows below data: true
            worksheet.Cells.Subtotal(
                dataArea,
                0,                                 // Group by column A
                ConsolidationFunction.Var,         // Var function
                new int[] { 8 },                   // Apply to column I
                true,                              // Replace existing subtotals
                true,                              // Insert page breaks
                true                               // Summary rows below data
            );

            // ------------------------------------------------------------
            // Enable outline (hierarchical) display
            // ------------------------------------------------------------
            worksheet.IsOutlineShown = true;               // Show outline symbols
            worksheet.Outline.SummaryRowBelow = true;     // Summary rows appear below detail rows
            worksheet.Outline.SummaryColumnRight = true;  // (optional) summary columns to the right

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}