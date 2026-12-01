// Title: How to sort Excel rows by a predefined priority list (High, Medium, Low) using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells custom sort rows based on a string array | Sort worksheet data by custom order list in Aspose.Cells .NET | Apply priority ranking to an Excel column with Aspose.Cells C# | Case‑insensitive custom sort implementation using Aspose.Cells | Save worksheet after custom priority sorting to XLSX with Aspose.Cells | Dictionary lookup for custom sort order in Aspose.Cells example
// Tags: custom string list sorting Aspose.Cells | priority order sorting Excel C# | dictionary rank lookup Aspose.Cells | write sorted data to XLSX Aspose.Cells | case-insensitive custom sort Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace CustomSortDemo
{
    // The example creates a workbook, fills it with ID and Priority columns, defines a custom priority array (High, Medium, Low), builds a case‑insensitive dictionary to map each priority to a rank, extracts rows into a list of tuples, sorts the list using the dictionary ranks, writes the sorted rows back to the worksheet, prints the sorted result, and saves the workbook as CustomSortedData.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with a header and a column that will be sorted
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Priority");

                // Sample rows (unsorted)
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Medium");

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Low");

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("High");

                sheet.Cells["A5"].PutValue(4);
                sheet.Cells["B5"].PutValue("Low");

                sheet.Cells["A6"].PutValue(5);
                sheet.Cells["B6"].PutValue("Medium");

                sheet.Cells["A7"].PutValue(6);
                sheet.Cells["B7"].PutValue("High");

                // Define the custom sort order list
                string[] customPriorityOrder = new[] { "High", "Medium", "Low" };

                // Build a dictionary for quick lookup of priority rank
                var priorityRank = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < customPriorityOrder.Length; i++)
                {
                    priorityRank[customPriorityOrder[i]] = i;
                }

                // Extract data rows into a list
                var dataRows = new List<(int Id, string Priority)>();
                for (int row = 1; row <= 6; row++) // rows 2‑7 (zero‑based index 1‑6)
                {
                    int id = sheet.Cells[row, 0].IntValue;
                    string priority = sheet.Cells[row, 1].StringValue;
                    dataRows.Add((id, priority));
                }

                // Sort using the custom priority order
                dataRows.Sort((x, y) =>
                {
                    int rankX = priorityRank.ContainsKey(x.Priority) ? priorityRank[x.Priority] : int.MaxValue;
                    int rankY = priorityRank.ContainsKey(y.Priority) ? priorityRank[y.Priority] : int.MaxValue;
                    return rankX.CompareTo(rankY);
                });

                // Write the sorted data back to the worksheet
                for (int i = 0; i < dataRows.Count; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(dataRows[i].Id);
                    sheet.Cells[i + 1, 1].PutValue(dataRows[i].Priority);
                }

                // Output the sorted result to the console
                Console.WriteLine("Sorted data based on custom priority order:");
                for (int row = 1; row <= 6; row++) // skip header row
                {
                    int id = sheet.Cells[row, 0].IntValue;
                    string priority = sheet.Cells[row, 1].StringValue;
                    Console.WriteLine($"ID: {id}, Priority: {priority}");
                }

                // Save the workbook to verify the result in Excel
                string outputPath = "CustomSortedData.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
