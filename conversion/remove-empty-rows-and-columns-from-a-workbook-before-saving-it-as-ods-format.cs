// Title: C# – Delete Blank Rows and Columns from an Excel Workbook and Export to ODS with Aspose.Cells
// Common Searches: Aspose.Cells C# delete empty rows before saving to ODS | How to remove blank columns from a worksheet using Aspose.Cells .NET | C# code to clean Excel file and export as OpenDocument Spreadsheet with Aspose.Cells | Remove empty rows and columns in each sheet and save as ODS using Aspose.Cells | Programmatically delete blank rows/columns in Excel and convert to ODS in C#
// Tags: delete empty rows Aspose.Cells | remove blank columns Aspose.Cells | save workbook as ODS Aspose.Cells | clean Excel worksheet before ODS export | iterate worksheets delete blank rows columns Aspose.Cells | cells.IsBlankColumn usage Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, iterates through each worksheet, deletes rows where Row.IsBlank is true and columns where Cells.IsBlankColumn returns true, then saves the cleaned workbook as an ODS file using Aspose.Cells SaveFormat.Ods.
class Program
{
    static void Main(string[] args)
    {
        // Input workbook path (first argument) or use a sample workbook created in code
        string inputPath = args.Length > 0 ? args[0] : null;
        string outputPath = "CleanedWorkbook.ods";

        try
        {
            Workbook workbook;

            // Load existing workbook if a valid path is provided
            if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a sample workbook with some empty rows/columns for demonstration
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["A2"].PutValue("Data1");
                sheet.Cells["B2"].PutValue("Data2");

                // Leave row 3 completely empty
                // Leave column C completely empty
                // Add data far to the right to ensure column deletion works
                sheet.Cells["E5"].PutValue("Extra");

                Console.WriteLine("Created sample workbook with intentional empty rows/columns.");
            }

            // Process each worksheet
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Cells cells = ws.Cells;

                try
                {
                    // ----- Remove empty rows -----
                    // Iterate from bottom to top to avoid index shifting after deletion
                    if (cells.MaxDataRow >= cells.MinDataRow && cells.MinDataRow >= 0)
                    {
                        for (int rowIndex = cells.MaxDataRow; rowIndex >= cells.MinDataRow; rowIndex--)
                        {
                            Row row = cells.Rows[rowIndex];
                            if (row.IsBlank)
                            {
                                cells.DeleteRows(rowIndex, 1);
                                Console.WriteLine($"Deleted empty row {rowIndex} in sheet \"{ws.Name}\".");
                            }
                        }
                    }

                    // ----- Remove empty columns -----
                    // Iterate from rightmost to leftmost
                    if (cells.MaxDataColumn >= cells.MinDataColumn && cells.MinDataColumn >= 0)
                    {
                        for (int colIndex = cells.MaxDataColumn; colIndex >= cells.MinDataColumn; colIndex--)
                        {
                            // Use Cells.IsBlankColumn to check if the column is empty
                            if (cells.IsBlankColumn(colIndex))
                            {
                                // Delete the blank column (updateReference = false)
                                cells.DeleteColumns(colIndex, 1, false);
                                Console.WriteLine($"Deleted empty column {colIndex} in sheet \"{ws.Name}\".");
                            }
                        }
                    }
                }
                catch (Exception wsEx)
                {
                    Console.WriteLine($"Error processing sheet \"{ws.Name}\": {wsEx.Message}");
                }
            }

            // Save the cleaned workbook as ODS
            workbook.Save(outputPath, SaveFormat.Ods);
            Console.WriteLine($"Workbook saved as ODS to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
