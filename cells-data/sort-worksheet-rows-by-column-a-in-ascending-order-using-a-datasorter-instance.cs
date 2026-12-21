// Title: Sorting worksheet rows by column A in ascending order with Aspose.Cells DataSorter (C#)
// Common Searches: C# Aspose.Cells DataSorter sort rows by first column ascending | How to sort an Excel range while excluding the header row using Aspose.Cells | Aspose.Cells example for sorting worksheet data by column index in C# | Programmatically sort Excel rows by column A with Aspose.Cells DataSorter | Using DataSorter to order rows in a workbook without affecting header in C#
// Tags: Aspose.Cells DataSorter ascending sort | C# sort Excel rows by column A | exclude header row Aspose.Cells sort | DataSorter sort range Excel C# | Aspose.Cells sort worksheet without header

using System;
using Aspose.Cells;

// The example creates a workbook, fills it with sample data including a header row, configures Aspose.Cells.DataSorter to sort rows by column A in ascending order, defines a CellArea that excludes the header, executes the sort, prints the sorted rows, and saves the workbook as SortedByColumnA.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data (including a header row)
            worksheet.Cells["A1"].PutValue("Name");
            worksheet.Cells["B1"].PutValue("Age");
            worksheet.Cells["C1"].PutValue("Score");

            worksheet.Cells["A2"].PutValue("John");
            worksheet.Cells["B2"].PutValue(25);
            worksheet.Cells["C2"].PutValue(85);

            worksheet.Cells["A3"].PutValue("Alice");
            worksheet.Cells["B3"].PutValue(30);
            worksheet.Cells["C3"].PutValue(92);

            worksheet.Cells["A4"].PutValue("Bob");
            worksheet.Cells["B4"].PutValue(22);
            worksheet.Cells["C4"].PutValue(78);

            // Configure the DataSorter to sort by column A (index 0) in ascending order
            workbook.DataSorter.Key1 = 0; // column A
            workbook.DataSorter.Order1 = SortOrder.Ascending;

            // Define the range that should be sorted (exclude the header row)
            CellArea sortArea = new CellArea
            {
                StartRow = 1,      // first data row (index 1)
                EndRow = 4,        // last row with data
                StartColumn = 0,   // column A
                EndColumn = 2      // column C
            };

            // Perform the sort operation
            workbook.DataSorter.Sort(worksheet.Cells, sortArea);

            // Output the header
            Console.WriteLine($"{worksheet.Cells[0, 0].StringValue}, {worksheet.Cells[0, 1].StringValue}, {worksheet.Cells[0, 2].StringValue}");

            // Output the sorted data to the console
            Console.WriteLine("Rows sorted by column A (ascending):");
            for (int row = sortArea.StartRow; row <= sortArea.EndRow; row++)
            {
                string name = worksheet.Cells[row, 0].StringValue;
                int age = worksheet.Cells[row, 1].IntValue;
                int score = worksheet.Cells[row, 2].IntValue;
                Console.WriteLine($"{name}, {age}, {score}");
            }

            // Save the workbook to verify the result
            string outputPath = "SortedByColumnA.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
