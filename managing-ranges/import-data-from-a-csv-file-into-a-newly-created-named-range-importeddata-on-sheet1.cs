// Title: Import CSV data into a named range called ImportedData on Sheet1 with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# import CSV file into worksheet and create a named range | Create a named range from CSV data using the Aspose.Cells .NET API | Load CSV into a DataTable and define an Excel named range programmatically with Aspose.Cells | How to use ImportTableOptions IsFieldNameShown when importing CSV into an Aspose.Cells workbook | Save imported CSV as XLSX and assign a specific named range using Aspose.Cells
// Tags: csv import to worksheet Aspose.Cells | create named range from DataTable Aspose.Cells | ImportTableOptions IsFieldNameShown usage | define Excel named range programmatically C# | save workbook as xlsx Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example reads a CSV file into a DataTable, creates a new Workbook, imports the data onto Sheet1 starting at cell A1 with column headers, calculates the imported area size, creates a named range named "ImportedData" that covers the imported cells, and saves the workbook as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Path to the CSV file (adjust as needed)
            string csvPath = "data.csv";

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"CSV file not found at path: {csvPath}");
                return;
            }

            // Load CSV data into a DataTable
            DataTable csvTable = LoadCsvIntoDataTable(csvPath);

            // Create a new workbook (empty)
            Workbook workbook = new Workbook();
            Worksheet sheet1 = workbook.Worksheets[0]; // Sheet1 by default
            sheet1.Name = "Sheet1";

            // Import the DataTable into the worksheet starting at cell A1 (row 0, column 0)
            ImportTableOptions importOptions = new ImportTableOptions
            {
                // Show column headers as the first row in the worksheet
                IsFieldNameShown = true
            };

            int firstRow = 0;
            int firstColumn = 0;
            sheet1.Cells.ImportData(csvTable, firstRow, firstColumn, importOptions);

            // Determine the size of the imported area
            int totalRows = csvTable.Rows.Count + (importOptions.IsFieldNameShown ? 1 : 0);
            int totalColumns = csvTable.Columns.Count;

            // Create a named range covering the imported data
            Aspose.Cells.Range importedRange = sheet1.Cells.CreateRange(firstRow, firstColumn, totalRows, totalColumns);
            importedRange.Name = "ImportedData";

            // Save the workbook
            string outputPath = "ImportedData.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"CSV data imported and saved to '{outputPath}'. Named range 'ImportedData' created on Sheet1.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    private static DataTable LoadCsvIntoDataTable(string filePath)
    {
        DataTable table = new DataTable();

        using (var reader = new StreamReader(filePath))
        {
            bool isFirstLine = true;
            while (!reader.EndOfStream)
            {
                string line = reader.ReadLine();
                if (line == null) continue;

                // Simple CSV split (does not handle quoted commas)
                string[] fields = line.Split(',');

                if (isFirstLine)
                {
                    // Create columns
                    foreach (string header in fields)
                    {
                        table.Columns.Add(header.Trim(), typeof(string));
                    }
                    isFirstLine = false;
                }
                else
                {
                    // Add data row
                    DataRow row = table.NewRow();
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
}
