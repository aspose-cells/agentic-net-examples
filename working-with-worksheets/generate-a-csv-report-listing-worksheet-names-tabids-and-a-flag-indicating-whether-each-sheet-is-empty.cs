using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are not provided, use default file names in the executable directory.
        string inputPath;
        string outputPath;

        if (args.Length >= 2)
        {
            inputPath = args[0];
            outputPath = args[1];
        }
        else
        {
            string exeDir = AppDomain.CurrentDomain.BaseDirectory;
            inputPath = Path.Combine(exeDir, "input.xlsx");
            outputPath = Path.Combine(exeDir, "worksheet_report.csv");
            Console.WriteLine("Usage: Program.exe <inputExcelPath> <outputCsvPath>");
            Console.WriteLine($"No arguments supplied. Falling back to defaults:");
            Console.WriteLine($"  Input  : {inputPath}");
            Console.WriteLine($"  Output : {outputPath}");
        }

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Prepare to write CSV.
            using (StreamWriter writer = new StreamWriter(outputPath, false, System.Text.Encoding.UTF8))
            {
                // Write CSV header.
                writer.WriteLine("WorksheetName,TabId,IsEmpty");

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    string sheetName = sheet.Name;
                    int tabId = sheet.TabId;

                    // Determine if the sheet is empty.
                    // MaxDataRow and MaxDataColumn return -1 when there is no data.
                    bool isEmpty = sheet.Cells.MaxDataRow < 0 && sheet.Cells.MaxDataColumn < 0;

                    // Escape commas in sheet names if necessary.
                    if (sheetName.Contains(",") || sheetName.Contains("\""))
                    {
                        sheetName = $"\"{sheetName.Replace("\"", "\"\"")}\"";
                    }

                    // Write the CSV line.
                    writer.WriteLine($"{sheetName},{tabId},{isEmpty}");
                }
            }

            Console.WriteLine($"Report generated successfully at '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}