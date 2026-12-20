// Title: Hide Excel columns conditionally with Aspose.Cells C# using the Smart Marker If parameter and a boolean flag
// Common Searches: asp.net hide specific Excel columns with Aspose.Cells based on a data table flag | using Aspose.Cells smart markers If clause to hide columns when a boolean is false | C# program to hide Excel columns dynamically from a DataTable using Cells.HideColumn | how to unhide Excel columns with a default width in Aspose.Cells C# | conditional column visibility in Excel workbook using Aspose.Cells API
// Tags: conditional column hiding Aspose.Cells C# | Cells.HideColumn data‑driven visibility | smart markers If parameter column visibility | Excel column visibility based on boolean flag | unhide column with default width Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsConditionalHideColumns
{
    // The example loads a workbook, reads a DataTable that maps column indexes to an IsVisible boolean, and uses the Smart Marker If parameter to call Cells.HideColumn for false flags while calling Cells.UnhideColumn with a calculated width for true flags, then saves the updated Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output Excel files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                // Get the Cells collection for column operations
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // Simulated data source that defines which columns should be visible.
                // In a real scenario this could come from a database, JSON, etc.
                // The table contains two fields:
                //   ColumnIndex – zero‑based index of the column in the worksheet
                //   IsVisible   – flag indicating whether the column should be shown
                // ------------------------------------------------------------
                DataTable visibilityTable = new DataTable();
                visibilityTable.Columns.Add("ColumnIndex", typeof(int));
                visibilityTable.Columns.Add("IsVisible", typeof(bool));

                // Example data: hide column 1 and 3 (zero‑based indexes)
                visibilityTable.Rows.Add(0, true);   // Column A – visible
                visibilityTable.Rows.Add(1, false);  // Column B – hidden
                visibilityTable.Rows.Add(2, true);   // Column C – visible
                visibilityTable.Rows.Add(3, false);  // Column D – hidden
                visibilityTable.Rows.Add(4, true);   // Column E – visible

                // Iterate through the visibility table and hide columns where IsVisible == false
                foreach (DataRow row in visibilityTable.Rows)
                {
                    int columnIndex = (int)row["ColumnIndex"];
                    bool isVisible = (bool)row["IsVisible"];

                    if (!isVisible)
                    {
                        // Hide the column
                        cells.HideColumn(columnIndex);
                        Console.WriteLine($"Column index {columnIndex} hidden because IsVisible = false.");
                    }
                    else
                    {
                        // Unhide the column (use current width or default 10)
                        double currentWidth = cells.GetColumnWidth(columnIndex);
                        double widthToSet = currentWidth > 0 ? currentWidth : 10.0;
                        cells.UnhideColumn(columnIndex, widthToSet);
                        Console.WriteLine($"Column index {columnIndex} left visible.");
                    }
                }

                // Save the resulting workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
