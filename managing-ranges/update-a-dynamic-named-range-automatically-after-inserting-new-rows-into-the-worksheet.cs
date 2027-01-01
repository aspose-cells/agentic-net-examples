// Title: How to automatically extend an Excel named range after inserting rows using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells update named range after inserting rows in worksheet | expand Excel named range dynamically when rows are added with Aspose.Cells | adjust RefersTo property of a named range after InsertRows in Aspose.Cells .NET | Aspose.Cells example for inserting rows and resizing a named range | programmatically modify Excel named range size after row insertion using Aspose.Cells
// Tags: Aspose.Cells InsertRows update named range | C# dynamic named range expansion Excel | RefersTo property modification Aspose.Cells | GetRangeByName after row insertion | Excel workbook save with updated named range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateDynamicNamedRange
{
    // The sample loads or creates an Excel workbook, defines a named range "MyRange" (A2:A5), inserts a new row at Excel row 3, recalculates the range dimensions, updates the named range's RefersTo formula to include the new row, verifies the change, and saves the workbook as output.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Load or create workbook
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // Populate sample data in column A (rows 2‑5)
                for (int i = 0; i < 4; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue($"Item {i + 1}");
                }

                // Create a named range "MyRange" that refers to A2:A5
                Aspose.Cells.Range initialRange = sheet.Cells.CreateRange(1, 0, 4, 1); // Row 1 (A2), 4 rows, 1 column
                Name name = workbook.Worksheets.Names[workbook.Worksheets.Names.Add("MyRange")];
                name.RefersTo = $"='{sheet.Name}'!$A${initialRange.FirstRow + 1}:$A${initialRange.FirstRow + initialRange.RowCount}";
                Console.WriteLine("Created named range \"MyRange\" referring to A2:A5.");
            }

            // Work with the first worksheet (assumed to contain the named range)
            Worksheet worksheet = workbook.Worksheets[0];
            string sheetName = worksheet.Name;

            // Retrieve the existing named range object
            Name myRangeName = workbook.Worksheets.Names["MyRange"];
            if (myRangeName == null)
            {
                Console.WriteLine("Named range \"MyRange\" does not exist. Exiting.");
                return;
            }

            // Get the current Range object for the name
            Aspose.Cells.Range currentRange = workbook.Worksheets.GetRangeByName("MyRange");
            if (currentRange == null)
            {
                Console.WriteLine("Failed to obtain the Range object for \"MyRange\". Exiting.");
                return;
            }

            Console.WriteLine($"Current named range address: {currentRange.FirstRow + 1}:{currentRange.FirstRow + currentRange.RowCount}");
            Console.WriteLine($"FirstRow = {currentRange.FirstRow}, RowCount = {currentRange.RowCount}");

            // Insert a new row at position 3 (zero‑based index 2) – this will push rows 3‑5 down
            int insertAtRow = 2; // corresponds to Excel row 3
            int rowsToInsert = 1;
            try
            {
                worksheet.Cells.InsertRows(insertAtRow, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} row(s) at Excel row {insertAtRow + 1}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error inserting rows: {ex.Message}");
                return;
            }

            // Expand the named range to include the newly inserted row
            int newRowCount = currentRange.RowCount + rowsToInsert;
            string startCell = CellsHelper.CellIndexToName(currentRange.FirstRow, currentRange.FirstColumn);
            string endCell = CellsHelper.CellIndexToName(currentRange.FirstRow + newRowCount - 1, currentRange.FirstColumn);
            string newRefersTo = $"='{sheetName}'!${startCell}:${endCell}";

            try
            {
                myRangeName.RefersTo = newRefersTo;
                Console.WriteLine($"Updated named range \"MyRange\" to refer to: {newRefersTo}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error updating named range: {ex.Message}");
                return;
            }

            // Verify the update
            Aspose.Cells.Range updatedRange = workbook.Worksheets.GetRangeByName("MyRange");
            if (updatedRange != null)
            {
                Console.WriteLine($"Verified updated range: FirstRow={updatedRange.FirstRow + 1}, RowCount={updatedRange.RowCount}");
            }
            else
            {
                Console.WriteLine("Failed to verify the updated range.");
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
