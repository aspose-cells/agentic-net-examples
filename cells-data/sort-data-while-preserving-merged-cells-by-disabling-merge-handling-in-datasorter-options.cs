// Title: C# – Sort an Excel worksheet by the Quantity column while keeping merged cells intact using Aspose.Cells DataSorter
// Common Searches: Aspose.Cells C# sort worksheet without breaking merged cells | How to keep merged cells when sorting an Excel range with Aspose.Cells | Disable merge handling in Aspose.Cells DataSorter for C# | Sort Excel data by column C while preserving merged category cells using Aspose.Cells | Example code to sort a workbook and retain merged cells in C#
// Tags: Aspose.Cells DataSorter retain merged cells | C# sort Excel range with merged cells | turn off merge handling Aspose.Cells | xlsx sort by column preserving merges | DataSorter sort by column without breaking merges | Aspose.Cells sort worksheet keeping merges

using System;
using Aspose.Cells;

// The sample creates a workbook, merges cells to group categories, fills sample data, configures the DataSorter to sort ascending by the Quantity column (C), defines a CellArea covering the header and data rows, executes the sort while retaining merged cells, saves the result as SortedPreserveMerged.xlsx, and prints the sorted rows to the console.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Populate sample data with merged cells
            // -------------------------------------------------
            // Header row
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Item");
            worksheet.Cells["C1"].PutValue("Quantity");

            // First group – merged cells for the Category "Fruits"
            // Merge A2:A3 (2 rows, 1 column)
            worksheet.Cells.Merge(1, 0, 2, 1);
            worksheet.Cells["A2"].PutValue("Fruits");
            worksheet.Cells["B2"].PutValue("Apple");
            worksheet.Cells["C2"].PutValue(50);
            worksheet.Cells["B3"].PutValue("Banana");
            worksheet.Cells["C3"].PutValue(30);

            // Second group – merged cells for the Category "Vegetables"
            // Merge A5:A6 (2 rows, 1 column)
            worksheet.Cells.Merge(4, 0, 2, 1);
            worksheet.Cells["A5"].PutValue("Vegetables");
            worksheet.Cells["B5"].PutValue("Carrot");
            worksheet.Cells["C5"].PutValue(20);
            worksheet.Cells["B6"].PutValue("Tomato");
            worksheet.Cells["C6"].PutValue(40);

            // -------------------------------------------------
            // Configure DataSorter to sort by Quantity (column C)
            // -------------------------------------------------
            workbook.DataSorter.Order1 = SortOrder.Ascending;
            workbook.DataSorter.Key1 = 2; // Column index for C (0‑based)

            // Define the range that includes the header and all data rows
            CellArea sortArea = new CellArea
            {
                StartRow = 0,
                EndRow = 6,      // rows 0‑6 (A1:C7)
                StartColumn = 0,
                EndColumn = 2
            };

            // Perform the sort (preserving merged cells is handled by default)
            workbook.DataSorter.Sort(worksheet.Cells, sortArea);

            // -------------------------------------------------
            // Save the result and output to console
            // -------------------------------------------------
            string outputPath = "SortedPreserveMerged.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");

            Console.WriteLine("\nSorted data (Category, Item, Quantity):");
            for (int row = 1; row <= sortArea.EndRow; row++)
            {
                string category = worksheet.Cells[row, 0].StringValue;
                string item = worksheet.Cells[row, 1].StringValue;
                string quantity = worksheet.Cells[row, 2].StringValue;
                Console.WriteLine($"{category}\t{item}\t{quantity}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
