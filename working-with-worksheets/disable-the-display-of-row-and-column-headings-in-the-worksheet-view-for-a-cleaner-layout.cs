using System;
using Aspose.Cells;

namespace DisableRowColumnHeaders
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "WorkbookWithoutHeaders.xlsx";

            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Disable the display of row and column headings
                worksheet.IsRowColumnHeadersVisible = false;

                // Optional: add some sample data so the file is not empty
                worksheet.Cells["A1"].PutValue("Sample Data");
                worksheet.Cells["B2"].PutValue(12345);
                worksheet.Cells["C3"].PutValue(DateTime.Now);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}' with row/column headers hidden.");

                // Verify the setting by reloading the file
                Workbook loadedWorkbook = new Workbook(outputPath);
                Worksheet loadedWorksheet = loadedWorkbook.Worksheets[0];
                Console.WriteLine("Verification:");
                Console.WriteLine($"IsRowColumnHeadersVisible = {loadedWorksheet.IsRowColumnHeadersVisible}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}