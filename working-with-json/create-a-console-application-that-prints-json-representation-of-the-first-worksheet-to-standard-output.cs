using System;
using System.Data;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsJsonExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file to process.
            string excelPath = args.Length > 0 ? args[0] : "sample.xlsx";

            try
            {
                // If the file does not exist, create a simple workbook with sample data.
                if (!File.Exists(excelPath))
                {
                    CreateSampleWorkbook(excelPath);
                }

                // Load the workbook.
                Workbook workbook = new Workbook(excelPath);

                // Ensure there is at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.Error.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Get the first worksheet.
                Worksheet firstSheet = workbook.Worksheets[0];

                // Export the worksheet data to a DataTable.
                // Determine the used range.
                int maxRow = firstSheet.Cells.MaxDataRow;
                int maxColumn = firstSheet.Cells.MaxDataColumn;

                // Export including column names (first row) as headers.
                DataTable dataTable = firstSheet.Cells.ExportDataTable(
                    0,                     // start row
                    0,                     // start column
                    maxRow + 1,            // total rows
                    maxColumn + 1,         // total columns
                    true);                 // export column names

                // Serialize the DataTable to JSON.
                string jsonResult = JsonSerializer.Serialize(dataTable, new JsonSerializerOptions
                {
                    WriteIndented = true
                });

                // Output the JSON to standard output.
                Console.WriteLine(jsonResult);
            }
            catch (Exception ex)
            {
                // Write any errors to standard error.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few rows of data and saves it to the specified path.
        /// This method is used when the input file does not exist.
        /// </summary>
        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data.
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Name");
            ws.Cells["C1"].PutValue("Score");

            ws.Cells["A2"].PutValue(1);
            ws.Cells["B2"].PutValue("Alice");
            ws.Cells["C2"].PutValue(85);

            ws.Cells["A3"].PutValue(2);
            ws.Cells["B3"].PutValue("Bob");
            ws.Cells["C3"].PutValue(92);

            ws.Cells["A4"].PutValue(3);
            ws.Cells["B4"].PutValue("Charlie");
            ws.Cells["C4"].PutValue(78);

            // Save the workbook in XLSX format.
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}