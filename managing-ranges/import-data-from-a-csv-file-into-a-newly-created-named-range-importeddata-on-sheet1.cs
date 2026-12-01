// Title: Import a CSV file into Sheet1 and create a named range "ImportedData" with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells import CSV into worksheet and assign named range | How to create a named range after loading CSV data using Aspose.Cells .NET | Aspose.Cells ImportTableOptions example for CSV import in C# | Save imported CSV as XLSX with a defined range using Aspose.Cells | Programmatically name a range in Aspose.Cells after CSV import
// Tags: import csv to worksheet Aspose.Cells C# | create named range programmatically Aspose.Cells | ImportTableOptions CSV Aspose.Cells | save workbook as xlsx Aspose.Cells | load csv into datatable Aspose.Cells | define range name Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example reads a CSV file into a DataTable, creates a new Workbook with Sheet1, imports the data starting at cell A1 using ImportTableOptions (showing field names), calculates the data dimensions, creates a Range covering the imported cells, assigns the name "ImportedData" to that range, and saves the workbook as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-csv-file>");
            return;
        }

        string csvPath = args[0];
        if (!File.Exists(csvPath))
        {
            Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
            return;
        }

        try
        {
            // 1. Load CSV data into a DataTable
            DataTable csvTable = LoadCsvIntoDataTable(csvPath);

            // 2. Create a new workbook and get the first worksheet (Sheet1)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // 3. Import the DataTable into the worksheet starting at cell A1
            //    Use ImportTableOptions (field names will be shown)
            ImportTableOptions importOptions = new ImportTableOptions
            {
                IsFieldNameShown = true
            };
            int importedRows = sheet.Cells.ImportData(csvTable, 0, 0, importOptions);

            // 4. Determine the range size (including header row)
            int totalRows = importedRows + (importOptions.IsFieldNameShown ? 1 : 0);
            int totalCols = csvTable.Columns.Count;

            // 5. Create a Range object that covers the imported data
            Aspose.Cells.Range importedRange = sheet.Cells.CreateRange(0, 0, totalRows, totalCols);

            // 6. Assign a name to the range
            importedRange.Name = "ImportedData";

            // 7. Save the workbook
            string directory = Path.GetDirectoryName(csvPath);
            if (string.IsNullOrEmpty(directory))
                directory = Environment.CurrentDirectory;

            string outputPath = Path.Combine(directory, "ImportedData.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("CSV data successfully imported and named range 'ImportedData' created.");
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <param name="filePath">Full path to the CSV file.</param>
    /// <returns>DataTable populated with CSV data.</returns>
    private static DataTable LoadCsvIntoDataTable(string filePath)
    {
        DataTable table = new DataTable();

        try
        {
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
                        // Create columns based on header row
                        foreach (string header in fields)
                        {
                            string columnName = string.IsNullOrWhiteSpace(header)
                                ? $"Column{table.Columns.Count + 1}"
                                : header.Trim();
                            table.Columns.Add(columnName, typeof(string));
                        }
                        isFirstLine = false;
                    }
                    else
                    {
                        // Add data rows
                        DataRow row = table.NewRow();
                        for (int i = 0; i < table.Columns.Count && i < fields.Length; i++)
                        {
                            row[i] = fields[i].Trim();
                        }
                        table.Rows.Add(row);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading CSV file: {ex.Message}");
            throw;
        }

        return table;
    }
}
