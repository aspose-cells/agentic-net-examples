using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data with unsorted month names in column C (index 2)
            // Row 0 will be the header
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["C1"].PutValue("Month");

            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue(100);
            sheet.Cells["C2"].PutValue("March");

            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B3"].PutValue(200);
            sheet.Cells["C3"].PutValue("January");

            sheet.Cells["A4"].PutValue(3);
            sheet.Cells["B4"].PutValue(150);
            sheet.Cells["C4"].PutValue("December");

            sheet.Cells["A5"].PutValue(4);
            sheet.Cells["B5"].PutValue(120);
            sheet.Cells["C5"].PutValue("July");

            sheet.Cells["A6"].PutValue(5);
            sheet.Cells["B6"].PutValue(180);
            sheet.Cells["C6"].PutValue("May");

            // Define the custom sort order for months (January to December)
            string[] monthOrder = new string[]
            {
                "January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November", "December"
            };

            // Add a temporary helper column (D) with numeric month order values
            const int helperColumn = 3; // Column D (zero‑based index)
            for (int row = 1; row <= 5; row++) // Data rows start at index 1
            {
                string month = sheet.Cells[row, 2].StringValue; // Column C
                int index = Array.IndexOf(monthOrder, month);
                // If month not found, assign a large number to push it to the end
                sheet.Cells[row, helperColumn].PutValue(index >= 0 ? index : 999);
            }

            // Configure the DataSorter to sort by the helper column
            DataSorter sorter = workbook.DataSorter;
            sorter.Order1 = SortOrder.Ascending;
            sorter.Key1 = helperColumn; // Sort by column D

            // Define the range to be sorted (including the helper column)
            CellArea sortArea = new CellArea
            {
                StartRow = 0,
                EndRow = 5,
                StartColumn = 0,
                EndColumn = helperColumn // include helper column
            };

            // Perform the sort
            sorter.Sort(sheet.Cells, sortArea);

            // Remove the helper column after sorting
            sheet.Cells.DeleteColumn(helperColumn);

            // Save the result to a file
            string outputPath = "SortedMonths.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}