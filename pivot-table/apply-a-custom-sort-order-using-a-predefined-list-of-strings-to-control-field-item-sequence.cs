// Title: How to apply a custom string‑based sort order to worksheet rows in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells sort worksheet rows by custom priority list | Define custom string order for Excel data using Aspose.Cells dictionary | Apply predefined list sorting to Excel column values with Aspose.Cells .NET | Save workbook after custom row ordering with Aspose.Cells C# | Display custom‑sorted Excel rows in console using Aspose.Cells
// Tags: custom row sorting Aspose.Cells | dictionary based sort order C# | write sorted data back to worksheet | save workbook as xlsx Aspose.Cells | console output of sorted Excel rows

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CustomSortOrderDemo
{
    // The example creates a workbook, fills it with ID, Priority, and Task columns, defines a priority dictionary (High → 0, Medium → 1, Low → 2), extracts the rows into a list of tuples, sorts the list using the dictionary to enforce the custom order, writes the sorted rows back to the worksheet, prints the sorted result to the console, and finally saves the workbook as 'CustomSortedWorkbook.xlsx'.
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
                // Header
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Priority");
                sheet.Cells["C1"].PutValue("Task");

                // Data rows (1‑based Excel addresses)
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Medium");
                sheet.Cells["C2"].PutValue("Write documentation");

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("High");
                sheet.Cells["C3"].PutValue("Fix critical bug");

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Low");
                sheet.Cells["C4"].PutValue("Refactor code");

                sheet.Cells["A5"].PutValue(4);
                sheet.Cells["B5"].PutValue("Medium");
                sheet.Cells["C5"].PutValue("Implement feature X");

                sheet.Cells["A6"].PutValue(5);
                sheet.Cells["B6"].PutValue("High");
                sheet.Cells["C6"].PutValue("Prepare release");

                // Define custom priority order: High > Medium > Low
                var priorityOrder = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
                {
                    { "High", 0 },
                    { "Medium", 1 },
                    { "Low", 2 }
                };

                // Collect data rows into a list for custom sorting
                var rowsData = new List<(int Id, string Priority, string Task)>();
                // Cells indices are zero‑based; data starts at row index 1 (Excel row 2) and ends at index 5 (Excel row 6)
                for (int row = 1; row <= 5; row++)
                {
                    int id = sheet.Cells[row, 0].IntValue;
                    string priority = sheet.Cells[row, 1].StringValue;
                    string task = sheet.Cells[row, 2].StringValue;
                    rowsData.Add((id, priority, task));
                }

                // Perform custom sort based on the defined priority order
                rowsData.Sort((x, y) =>
                    priorityOrder.TryGetValue(x.Priority, out int ix) && priorityOrder.TryGetValue(y.Priority, out int iy)
                        ? ix.CompareTo(iy)
                        : string.Compare(x.Priority, y.Priority, StringComparison.OrdinalIgnoreCase));

                // Write sorted data back to the worksheet
                for (int i = 0; i < rowsData.Count; i++)
                {
                    int targetRow = i + 1; // zero‑based row index where data starts
                    sheet.Cells[targetRow, 0].PutValue(rowsData[i].Id);
                    sheet.Cells[targetRow, 1].PutValue(rowsData[i].Priority);
                    sheet.Cells[targetRow, 2].PutValue(rowsData[i].Task);
                }

                // Output the sorted data to the console
                Console.WriteLine("Sorted data (by custom priority order):");
                for (int row = 1; row <= 5; row++)
                {
                    string id = sheet.Cells[row, 0].StringValue;
                    string priority = sheet.Cells[row, 1].StringValue;
                    string task = sheet.Cells[row, 2].StringValue;
                    Console.WriteLine($"{id}\t{priority}\t{task}");
                }

                // Save the workbook (optional)
                string outputPath = "CustomSortedWorkbook.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error saving workbook: " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred: " + ex.Message);
            }
        }
    }
}
