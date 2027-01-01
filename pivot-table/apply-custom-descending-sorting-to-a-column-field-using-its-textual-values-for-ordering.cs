// Title: Apply a custom descending text sort to a worksheet column with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells custom descending sort for text values in a column | How to sort Excel column by predefined string order using Aspose.Cells | Manual column sorting in Aspose.Cells when SortOptions is not available | Implement custom text ranking for worksheet column with Aspose.Cells .NET | Save a workbook after applying a custom string sort with Aspose.Cells
// Tags: custom descending text sort Aspose.Cells | manual column sorting with predefined array C# | fallback sorting without SortOptions Aspose.Cells | write sorted values to worksheet Aspose.Cells | save workbook as Xlsx using Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

// Creates a new workbook, fills column A with string values, defines a custom descending order array, manually sorts the column based on that order (as a fallback when SortOptions is unavailable), writes the sorted values back to the worksheet, and saves the file as CustomSorted.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate a column with textual values.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Sample textual data in column A (index 0)
            string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
            for (int i = 0; i < items.Length; i++)
            {
                // PutValue places the string into cell A{i+1}
                cells[i, 0].PutValue(items[i]);
            }

            // ---------------------------------------------------------------
            // 2. Define a custom descending order for the textual values.
            //    The order array lists the values from highest to lowest.
            // ---------------------------------------------------------------
            string[] customOrder = new string[]
            {
                "Elderberry", // highest
                "Date",
                "Cherry",
                "Banana",
                "Apple"       // lowest
            };

            // ---------------------------------------------------------------
            // 3. Perform custom sorting manually (fallback when SortOptions is unavailable).
            // ---------------------------------------------------------------
            // Read current values into a list
            List<string> values = new List<string>();
            for (int i = 0; i < items.Length; i++)
            {
                values.Add(cells[i, 0].StringValue);
            }

            // Sort based on the position in customOrder (lower index = higher rank)
            values.Sort((a, b) =>
            {
                int indexA = Array.IndexOf(customOrder, a);
                int indexB = Array.IndexOf(customOrder, b);
                // If a value is not found, place it after known values
                if (indexA == -1) indexA = customOrder.Length;
                if (indexB == -1) indexB = customOrder.Length;
                return indexA.CompareTo(indexB); // ascending by rank (customOrder is descending)
            });

            // Write sorted values back to the worksheet
            for (int i = 0; i < values.Count; i++)
            {
                cells[i, 0].PutValue(values[i]);
            }

            // ---------------------------------------------------------------
            // 4. Save the sorted workbook.
            // ---------------------------------------------------------------
            string outputFile = "CustomSorted.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook sorted successfully and saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Report any runtime errors.
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
