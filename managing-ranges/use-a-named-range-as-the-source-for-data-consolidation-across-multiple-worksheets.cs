// Title: Consolidate data across multiple worksheets using named ranges in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# consolidate rows from several worksheets using a named range | How to retrieve a global named range and copy its values to another sheet in Aspose.Cells | C# code to merge monthly worksheet data into a single sheet with Aspose.Cells | Using named ranges as data source for consolidation in Aspose.Cells .NET | Apply header styling after consolidating named range data with Aspose.Cells
// Tags: named range consolidation Aspose.Cells C# | retrieve global named range Aspose.Cells | copy range values between worksheets Aspose.Cells | multi‑sheet data merge Aspose.Cells | header style formatting Aspose.Cells

using System;
using Aspose.Cells;

namespace ConsolidateUsingNamedRange
{
    // The example creates a workbook with three monthly worksheets, defines a named range for each sheet, adds a 'Consolidated' worksheet, retrieves each named range by its global name, copies the data rows (excluding headers) into the destination sheet while inserting the source sheet name, applies a bold gray style to the header row, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting workbook will be saved
                const string outputPath = "ConsolidatedOutput.xlsx";

                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // -----------------------------------------------------------------
                // 1. Create source worksheets with sample data and a named range
                // -----------------------------------------------------------------
                string[] sheetNames = { "January", "February", "March" };
                foreach (string name in sheetNames)
                {
                    // Add a new worksheet (the first worksheet already exists)
                    Worksheet ws = name == workbook.Worksheets[0].Name
                        ? workbook.Worksheets[0]
                        : workbook.Worksheets.Add(name);

                    // Populate sample data (Header + 4 rows)
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Sales");
                    for (int i = 0; i < 4; i++)
                    {
                        ws.Cells[i + 1, 0].PutValue($"Item {i + 1}");
                        ws.Cells[i + 1, 1].PutValue((i + 1) * 10 + (name[0] - 'A') * 5); // varied numbers
                    }

                    // Define a named range that covers the data (including header)
                    string rangeName = $"{name}Data";
                    ws.Cells.CreateRange("A1:B5").Name = rangeName;
                }

                // -----------------------------------------------------------------
                // 2. Add a destination worksheet where the consolidation will be placed
                // -----------------------------------------------------------------
                Worksheet destSheet = workbook.Worksheets.Add("Consolidated");
                // Write a header for the consolidated view
                destSheet.Cells["A1"].PutValue("Source Sheet");
                destSheet.Cells["B1"].PutValue("Product");
                destSheet.Cells["C1"].PutValue("Sales");

                // -----------------------------------------------------------------
                // 3. Loop through each source worksheet, retrieve its named range,
                //    and consolidate it into the destination sheet.
                // -----------------------------------------------------------------
                int destStartRow = 1; // Row index (0‑based) after the header row

                foreach (string name in sheetNames)
                {
                    // Retrieve the named range from the workbook (global scope)
                    string rangeName = $"{name}Data";
                    Aspose.Cells.Range srcRange = workbook.Worksheets.GetRangeByName(rangeName);
                    if (srcRange == null)
                    {
                        Console.WriteLine($"Named range \"{rangeName}\" not found. Skipping sheet \"{name}\".");
                        continue;
                    }

                    // The source range includes the header row; we will copy only the data rows.
                    int dataRows = srcRange.RowCount - 1;
                    int dataCols = srcRange.ColumnCount; // not used but kept for clarity

                    // Copy each data row
                    for (int r = 0; r < dataRows; r++)
                    {
                        // Write source sheet name
                        destSheet.Cells[destStartRow + r, 0].PutValue(name);

                        // Copy Product (first column of source, offset by 1 to skip header)
                        Cell srcProductCell = srcRange[r + 1, 0];
                        destSheet.Cells[destStartRow + r, 1].PutValue(srcProductCell.Value);

                        // Copy Sales (second column of source)
                        Cell srcSalesCell = srcRange[r + 1, 1];
                        destSheet.Cells[destStartRow + r, 2].PutValue(srcSalesCell.Value);
                    }

                    // Update the next start row for the following sheet
                    destStartRow += dataRows;
                }

                // -----------------------------------------------------------------
                // 4. Apply a simple style to the header row for readability
                // -----------------------------------------------------------------
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;

                // Apply the style to each header cell individually
                destSheet.Cells["A1"].SetStyle(headerStyle);
                destSheet.Cells["B1"].SetStyle(headerStyle);
                destSheet.Cells["C1"].SetStyle(headerStyle);

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
