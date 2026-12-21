// Title: Import a DataTable into an Excel worksheet at A1 and overwrite existing cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# import DataTable starting at A1 without appending existing rows | how to replace worksheet data when importing a DataTable using Aspose.Cells | set firstRow parameter to zero in Aspose.Cells import to overwrite sheet | C# Aspose.Cells write column headers and data rows over existing Excel content | overwrite Excel sheet content with new DataTable using Aspose.Cells API
// Tags: import DataTable to Excel worksheet Aspose.Cells C# | overwrite existing worksheet cells Aspose.Cells | firstRow offset zero Aspose.Cells import | write column headers manually Aspose.Cells | save workbook as Xlsx Aspose.Cells C#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsImportDemo
{
    // Demonstrates how to import a DataTable into a new workbook, write column headers and rows starting at row 0 (A1) to replace any existing data on the worksheet, and save the file as an XLSX using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a sample DataTable (the source of the new dataset)
                // ------------------------------------------------------------
                DataTable sourceTable = new DataTable("Products");
                sourceTable.Columns.Add("ID", typeof(int));
                sourceTable.Columns.Add("Name", typeof(string));
                sourceTable.Columns.Add("Price", typeof(double));

                sourceTable.Rows.Add(1, "Apple", 2.5);
                sourceTable.Rows.Add(2, "Orange", 1.8);
                sourceTable.Rows.Add(3, "Banana", 1.2);

                // ------------------------------------------------------------
                // 2. Create a Workbook and import the DataTable starting at A1 (row 0, column 0)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure the target worksheet exists (use the first sheet)
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "ImportedData";

                // Import the DataTable manually (firstRow offset = 0 to overwrite any existing data)
                Cells cells = sheet.Cells;
                int startRow = 0;
                int startColumn = 0;

                // Write column headers
                for (int col = 0; col < sourceTable.Columns.Count; col++)
                {
                    cells[startRow, startColumn + col].PutValue(sourceTable.Columns[col].ColumnName);
                }

                // Write data rows
                for (int row = 0; row < sourceTable.Rows.Count; row++)
                {
                    for (int col = 0; col < sourceTable.Columns.Count; col++)
                    {
                        cells[startRow + 1 + row, startColumn + col].PutValue(sourceTable.Rows[row][col]);
                    }
                }

                // ------------------------------------------------------------
                // 3. Save the workbook to an Excel file to verify the result
                // ------------------------------------------------------------
                string outputPath = "ImportedData.xlsx";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Data imported successfully and saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
