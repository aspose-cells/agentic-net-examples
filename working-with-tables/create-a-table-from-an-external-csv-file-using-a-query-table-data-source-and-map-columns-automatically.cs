using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsCsvQueryTableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the CSV file (ensure this file exists in the same folder as the executable)
            string csvFileName = "data.csv";
            string csvFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, csvFileName);

            if (!File.Exists(csvFilePath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvFilePath}'.");
                return;
            }

            try
            {
                // Load the CSV file into a workbook
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                Workbook workbook = new Workbook(csvFilePath, loadOptions);
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "CsvData";

                // Determine the used range after loading
                int lastRow = worksheet.Cells.MaxDataRow;
                int lastColumn = worksheet.Cells.MaxDataColumn;

                // Create a ListObject (Excel table) from the imported range
                int loIndex = worksheet.ListObjects.Add(0, 0, lastRow, lastColumn, true);
                ListObject listObject = worksheet.ListObjects[loIndex];

                // Apply a simple table style
                listObject.TableStyleType = TableStyleType.TableStyleMedium2;
                listObject.ShowTableStyleFirstColumn = false;
                listObject.ShowTableStyleLastColumn = false;

                // Save the workbook to an XLSX file
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "CsvQueryTableOutput.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"CSV data successfully imported and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the CSV file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}