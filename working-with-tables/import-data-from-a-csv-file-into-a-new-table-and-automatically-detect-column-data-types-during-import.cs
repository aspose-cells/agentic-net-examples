// Title: Import CSV into an Excel table with automatic column type detection using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells load csv and create table with detected data types | how to use TxtLoadOptions to auto-detect numeric and date columns in CSV | Aspose.Cells import csv as ListObject preserving header row | convert csv file to xlsx table with automatic type conversion in .NET | sample code for loading csv into workbook and adding ListObject Aspose.Cells
// Tags: Aspose.Cells TxtLoadOptions automatic type detection | CSV to Excel table conversion Aspose.Cells .NET | ListObject creation from CSV workbook | ConvertNumericData ConvertDateTimeData options | C# load CSV with header row preservation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

// The example checks for a CSV file (creating a sample if missing), configures TxtLoadOptions to automatically convert numeric and date values, loads the CSV into a Workbook, adds a ListObject that spans the used range, saves the result as an XLSX file, and prints the detected data type for each column.
class Program
{
    static void Main()
    {
        // Path to the CSV file.
        string csvPath = "data.csv";

        // Ensure the CSV file exists; create a sample if it does not.
        if (!File.Exists(csvPath))
        {
            Console.WriteLine($"CSV file not found at '{csvPath}'. Creating a sample CSV file.");
            string[] sampleLines =
            {
                "Name,Age,JoinDate,Salary",
                "\"Alice\",30,2022-01-15,55000.75",
                "\"Bob\",25,2021-07-01,48000",
                "\"Charlie\",35,2020-03-20,72000.5"
            };
            File.WriteAllLines(csvPath, sampleLines);
        }

        try
        {
            // Configure load options for automatic type detection.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',               // CSV separator
                HasTextQualifier = true,       // Handles quoted strings
                ConvertNumericData = true,     // Convert numbers
                ConvertDateTimeData = true     // Convert dates
            };

            // Load the CSV file into a workbook.
            Workbook workbook = new Workbook(csvPath, loadOptions);
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the used range.
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxCol = worksheet.Cells.MaxDataColumn;

            // Add a table (ListObject) that spans the used range.
            int tableIndex = worksheet.ListObjects.Add(0, 0, maxRow, maxCol, true);
            ListObject table = worksheet.ListObjects[tableIndex];

            // Configure basic table options.
            table.ShowHeaderRow = true;   // Header row is already present in CSV.

            // Save the workbook as an Excel file.
            string outputPath = "output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"CSV data successfully imported and saved as '{outputPath}'.");
            Console.WriteLine("Detected column data types:");
            for (int col = 0; col <= maxCol; col++)
            {
                // Row 1 (index 1) is the first data row after the header.
                Cell firstDataCell = worksheet.Cells[1, col];
                Console.WriteLine($"  Column {col + 1}: {firstDataCell.Type}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during import:");
            Console.WriteLine(ex.Message);
        }
    }
}
