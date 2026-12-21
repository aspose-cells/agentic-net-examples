// Title: How to clear a specific column filter in an Aspose.Cells ListObject (AutoFilter) using C#
// Common Searches: Aspose.Cells C# remove filter from a ListObject column | clear AutoFilter for a specific table field using Aspose.Cells .NET | reset column filter in an Excel worksheet programmatically with Aspose.Cells | how to refresh AutoFilter after clearing a filter in Aspose.Cells | remove specific field filter from Excel table using C# Aspose.Cells
// Tags: Aspose.Cells ListObject RemoveFilter | C# clear AutoFilter column in Excel workbook | Aspose.Cells restore table column items after filter | AutoFilter Refresh after clearing filter Aspose.Cells | remove specific field filter using Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ClearRowFieldFilterDemo
{
    // The sample creates a workbook, adds a ListObject, applies an AutoFilter on the 'Department' column, then clears that filter with RemoveFilter, refreshes the view, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to save the generated workbook
                const string outputPath = "ClearRowFieldFilterDemo.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Department");
                sheet.Cells["C1"].PutValue("Salary");

                // Data rows
                sheet.Cells["A2"].PutValue("John");
                sheet.Cells["B2"].PutValue("HR");
                sheet.Cells["C2"].PutValue(5000);

                sheet.Cells["A3"].PutValue("Mary");
                sheet.Cells["B3"].PutValue("Finance");
                sheet.Cells["C3"].PutValue(6000);

                sheet.Cells["A4"].PutValue("Peter");
                sheet.Cells["B4"].PutValue("HR");
                sheet.Cells["C4"].PutValue(5500);

                sheet.Cells["A5"].PutValue("Lucy");
                sheet.Cells["B5"].PutValue("IT");
                sheet.Cells["C5"].PutValue(7000);

                // Create a ListObject (table) that includes all data (A1:C5)
                int listObjectIndex = sheet.ListObjects.Add(0, 0, 4, 2, true);
                ListObject table = sheet.ListObjects[listObjectIndex];
                // The Name property may not be available in some versions; omit setting it.

                // Ensure the table has an AutoFilter
                if (table.AutoFilter == null)
                {
                    Console.WriteLine("AutoFilter is not available on the table.");
                    return;
                }

                // Apply a filter on the 'Department' column (column index 1, zero‑based)
                // This will hide rows where Department is not "HR"
                table.AutoFilter.Filter(1, "HR");
                Console.WriteLine("Filter applied: showing only rows where Department = \"HR\".");

                // Display which rows are currently visible
                Console.WriteLine("Visible rows after filter:");
                for (int row = 1; row <= 4; row++) // data rows start at index 1 (row 2 in Excel)
                {
                    if (!sheet.Cells.Rows[row].IsHidden)
                    {
                        Console.WriteLine($"Row {row + 1}: {sheet.Cells[row, 0].StringValue}, {sheet.Cells[row, 1].StringValue}, {sheet.Cells[row, 2].IntValue}");
                    }
                }

                // ----- Clear the filter on the specific row field (Department) -----
                // RemoveFilter restores the full item list for that column
                table.AutoFilter.RemoveFilter(1);
                Console.WriteLine("\nFilter cleared for the 'Department' column.");

                // Refresh the view (mirrors UI behavior)
                table.AutoFilter.Refresh();

                // Display rows after clearing the filter
                Console.WriteLine("Visible rows after clearing filter:");
                for (int row = 1; row <= 4; row++)
                {
                    Console.WriteLine($"Row {row + 1}: {sheet.Cells[row, 0].StringValue}, {sheet.Cells[row, 1].StringValue}, {sheet.Cells[row, 2].IntValue}");
                }

                // Save the workbook to verify the result
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
