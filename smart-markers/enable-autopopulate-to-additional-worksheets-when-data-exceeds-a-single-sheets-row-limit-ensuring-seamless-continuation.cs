// Title: C# – Populate multiple Excel worksheets with Aspose.Cells smart markers when data exceeds the sheet row limit
// Common Searches: asp.net core split smart marker data into multiple worksheets using Aspose.Cells | c# automatically add new Excel sheets when DataTable rows exceed 1,048,576 with WorkbookDesigner | how to copy a template worksheet for each data chunk in Aspose.Cells smart markers | populate large CSV into Excel using Aspose.Cells smart markers across several sheets | process specific worksheet index while preserving unrecognized markers in Aspose.Cells
// Tags: Aspose.Cells WorkbookDesigner multi-sheet population | smart markers pagination for Excel row limit | auto generate extra worksheets from DataTable C# | duplicate template sheet per data chunk Aspose.Cells | process designated worksheet using WorkbookDesigner

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AutoPopulateMultipleSheets
{
    // The example loads a template workbook containing smart markers, determines the maximum rows per sheet, splits a large DataTable into chunks, copies the template sheet for each chunk, binds each chunk as the 'Data' source to a WorkbookDesigner, processes only the target worksheet while preserving unknown markers, and saves the workbook with data distributed across multiple worksheets.
    class Program
    {
        // Excel .xlsx maximum rows per worksheet
        private const int MaxRowsPerSheet = 1048576;

        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: AutoPopulateMultipleSheets <template.xlsx> <output.xlsx> [data.csv]");
                    return;
                }

                string templatePath = args[0];
                string outputPath = args[1];
                string csvPath = args.Length >= 3 ? args[2] : null;

                // Load template workbook (must contain smart markers like &=Data.Name, &=Data.Age)
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file not found: {templatePath}");
                    return;
                }

                Workbook workbook = new Workbook(templatePath);
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Load or generate data source
                DataTable sourceTable = csvPath != null ? LoadCsvToDataTable(csvPath) : GenerateDummyData(2500000);
                if (sourceTable == null || sourceTable.Rows.Count == 0)
                {
                    Console.WriteLine("No data to process.");
                    return;
                }

                // Determine how many rows can be placed on a sheet (reserve 1 row for header)
                int headerRows = 1;
                int rowsPerSheet = MaxRowsPerSheet - headerRows;
                int totalRows = sourceTable.Rows.Count;
                int requiredSheets = (int)Math.Ceiling((double)totalRows / rowsPerSheet);

                Console.WriteLine($"Total rows: {totalRows}");
                Console.WriteLine($"Rows per sheet (excluding header): {rowsPerSheet}");
                Console.WriteLine($"Sheets required: {requiredSheets}");

                // Process each chunk
                for (int sheetIndex = 0; sheetIndex < requiredSheets; sheetIndex++)
                {
                    // Determine range of rows for this chunk
                    int startRow = sheetIndex * rowsPerSheet;
                    int endRow = Math.Min(startRow + rowsPerSheet, totalRows);

                    // Create a DataTable containing only the rows for this chunk
                    DataTable chunkTable = sourceTable.Clone(); // copy schema
                    for (int i = startRow; i < endRow; i++)
                    {
                        chunkTable.ImportRow(sourceTable.Rows[i]);
                    }

                    // For the first sheet, we already have the template at index 0.
                    // For subsequent sheets, copy the template sheet.
                    int targetSheetIndex;
                    if (sheetIndex == 0)
                    {
                        targetSheetIndex = 0;
                    }
                    else
                    {
                        // Copy the original template sheet (index 0) to a new sheet
                        targetSheetIndex = workbook.Worksheets.AddCopy(0);
                        // Optionally rename the sheet for clarity
                        workbook.Worksheets[targetSheetIndex].Name = $"DataPage{sheetIndex + 1}";
                    }

                    // Bind the chunk data to the designer
                    designer.SetDataSource("Data", chunkTable);

                    // Process only the target sheet. Preserve unrecognized markers (true) to avoid errors.
                    designer.Process(targetSheetIndex, true);

                    Console.WriteLine($"Processed sheet index {targetSheetIndex} with rows {startRow} - {endRow - 1}");
                }

                // Save the final workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static DataTable LoadCsvToDataTable(string csvFilePath)
        {
            if (!File.Exists(csvFilePath))
            {
                Console.WriteLine($"CSV file not found: {csvFilePath}");
                return null;
            }

            DataTable table = new DataTable("Data");
            using (var reader = new StreamReader(csvFilePath))
            {
                bool isFirstLine = true;
                while (!reader.EndOfStream)
                {
                    var line = reader.ReadLine();
                    if (line == null) continue;

                    var fields = line.Split(',');

                    if (isFirstLine)
                    {
                        // Create columns
                        foreach (var header in fields)
                        {
                            table.Columns.Add(header.Trim(), typeof(string));
                        }
                        isFirstLine = false;
                    }
                    else
                    {
                        // Add data row
                        var row = table.NewRow();
                        for (int i = 0; i < fields.Length && i < table.Columns.Count; i++)
                        {
                            row[i] = fields[i].Trim();
                        }
                        table.Rows.Add(row);
                    }
                }
            }

            return table;
        }

        /// <summary>
        /// Generates a dummy DataTable with the specified number of rows.
        /// Columns: Id (int), Name (string), Value (double)
        /// </summary>
        private static DataTable GenerateDummyData(int rowCount)
        {
            DataTable table = new DataTable("Data");
            table.Columns.Add("Id", typeof(int));
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Value", typeof(double));

            for (int i = 1; i <= rowCount; i++)
            {
                DataRow row = table.NewRow();
                row["Id"] = i;
                row["Name"] = $"Item_{i}";
                row["Value"] = Math.Round(i * 0.1, 2);
                table.Rows.Add(row);
            }

            return table;
        }
    }
}
