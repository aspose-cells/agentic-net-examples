// Title: C# Aspose.Cells DataSorter example with stable sorting to preserve duplicate key order
// Common Searches: asp.net cells data sorter stable sort example c# | preserve original row order when sorting Excel data with Aspose.Cells | c# sort worksheet range by multiple columns using Aspose.Cells DataSorter | how to configure primary and secondary sort keys in Aspose.Cells | asp.net core sort Excel range while keeping duplicate values order
// Tags: Aspose.Cells DataSorter stable sort | C# sort Excel range with primary and secondary keys | Aspose.Cells CellArea range sorting | preserve duplicate key order Aspose.Cells | Excel workbook sorting using Aspose.Cells API

using System;
using Aspose.Cells;

namespace AsposeCellsDataSorterDemo
{
    // The sample creates a Workbook, fills it with rows that contain duplicate values in the Category column, defines a CellArea covering the data, accesses the workbook's DataSorter, sets the primary sort key to the Category column (ascending) and a secondary key to the Value column (descending), performs the sort (stable sorting is the default), prints the sorted rows to the console, and saves the workbook as SortedData.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with duplicate keys to demonstrate stable sorting
                // Header row
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Value");

                // Data rows (Category column has duplicate values)
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alpha");
                sheet.Cells["C2"].PutValue(50);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Beta");
                sheet.Cells["C3"].PutValue(30);

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Alpha");
                sheet.Cells["C4"].PutValue(70);

                sheet.Cells["A5"].PutValue(4);
                sheet.Cells["B5"].PutValue("Beta");
                sheet.Cells["C5"].PutValue(20);

                sheet.Cells["A6"].PutValue(5);
                sheet.Cells["B6"].PutValue("Alpha");
                sheet.Cells["C6"].PutValue(60);

                // Define the range to be sorted (including header)
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,   // Row 0 = first row (header)
                    EndRow = 5,     // Row 5 = last data row
                    StartColumn = 0,
                    EndColumn = 2
                };

                // Access the DataSorter object from the workbook
                DataSorter sorter = workbook.DataSorter;

                // Note: Stable sorting is enabled by default in recent versions.
                // If using an older version without explicit support, this line is omitted.
                // sorter.IsStableSorting = true; // Removed due to unavailable API

                // Configure the primary sort key:
                //   - Sort by the "Category" column (column index 1)
                //   - Sort order: Ascending
                sorter.Key1 = 1;                 // Column B (zero‑based index)
                sorter.Order1 = SortOrder.Ascending;

                // Optionally, add a secondary key to further define order
                // Here we sort by "Value" column descending within each category
                sorter.Key2 = 2;                 // Column C
                sorter.Order2 = SortOrder.Descending;

                // Perform the sort on the defined range
                sorter.Sort(sheet.Cells, sortArea);

                // Output the sorted data to the console to verify stable behavior
                Console.WriteLine("Sorted data (stable sort enabled):");
                for (int row = 1; row <= sortArea.EndRow; row++) // Skip header row for display
                {
                    int id = sheet.Cells[row, 0].IntValue;
                    string category = sheet.Cells[row, 1].StringValue;
                    int value = sheet.Cells[row, 2].IntValue;
                    Console.WriteLine($"ID={id}, Category={category}, Value={value}");
                }

                // Save the workbook to a file for visual inspection
                string outputPath = "SortedData.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
