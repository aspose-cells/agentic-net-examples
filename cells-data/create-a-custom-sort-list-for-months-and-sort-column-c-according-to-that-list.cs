// Title: Sort Excel column by custom month order using Aspose.Cells DataSorter in C#
// Common Searches: asp.net sort Excel column C by custom month list using Aspose.Cells | c# Aspose.Cells DataSorter example for month ordering | how to sort Excel rows by month name with Aspose.Cells in C# | using a helper column to sort months in an Aspose.Cells workbook | custom month sorting for an Xlsx file with Aspose.Cells C# code
// Tags: Aspose.Cells DataSorter custom month order | C# Excel month sorting with helper column | custom list sorting Aspose.Cells Xlsx | Excel column sort by predefined order C# | Aspose.Cells sort range by auxiliary column

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace CustomMonthSortExample
{
    // The example creates a workbook, fills columns A‑C with IDs, values, and unsorted month names, defines a January‑December order array, maps each month to an index via a dictionary, writes the indices to a helper column D, configures Aspose.Cells.DataSorter to sort by that helper column, sorts the range A1:D13, removes the helper column, prints the sorted months from column C, and saves the workbook as SortedMonths.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Header in row 0
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["C1"].PutValue("Month");

                // Sample rows (unsorted months)
                string[] sampleMonths = new string[]
                {
                    "March", "January", "December", "July", "May", "October",
                    "February", "August", "November", "June", "September", "April"
                };

                for (int i = 0; i < sampleMonths.Length; i++)
                {
                    int row = i + 1; // data starts at row 1 (second row)
                    sheet.Cells[row, 0].PutValue(i + 1);               // ID
                    sheet.Cells[row, 1].PutValue(i * 10);              // Some numeric value
                    sheet.Cells[row, 2].PutValue(sampleMonths[i]);     // Month name
                }

                // Define the custom month order (full month names)
                string[] monthOrder = new string[]
                {
                    "January", "February", "March", "April", "May", "June",
                    "July", "August", "September", "October", "November", "December"
                };

                // Build a lookup dictionary: month name -> order index
                var monthIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < monthOrder.Length; i++)
                {
                    monthIndex[monthOrder[i]] = i + 1; // 1‑based index
                }

                // Add a helper column (D) with the month order index
                sheet.Cells["D1"].PutValue("MonthOrder");
                for (int i = 0; i < sampleMonths.Length; i++)
                {
                    int row = i + 1;
                    int order = monthIndex.TryGetValue(sampleMonths[i], out int idx) ? idx : 0;
                    sheet.Cells[row, 3].PutValue(order);
                }

                // Configure the DataSorter to sort by the helper column (D)
                DataSorter sorter = workbook.DataSorter;
                sorter.Order1 = SortOrder.Ascending;
                sorter.Key1 = sheet.Cells["D1"].Column; // Column D (index 3)

                // Define the range to sort (including header row)
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,
                    EndRow = sampleMonths.Length,   // includes header + all data rows
                    StartColumn = 0,
                    EndColumn = 3                  // columns A to D
                };

                // Perform the sort
                sorter.Sort(sheet.Cells, sortArea);

                // Remove the helper column after sorting
                sheet.Cells.DeleteColumn(3);

                // Output the sorted month column to console
                Console.WriteLine("Sorted Months (Column C):");
                for (int row = 1; row <= sampleMonths.Length; row++)
                {
                    Console.WriteLine($"{row}: {sheet.Cells[row, 2].StringValue}");
                }

                // Save the workbook to verify the result
                string outputPath = "SortedMonths.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
