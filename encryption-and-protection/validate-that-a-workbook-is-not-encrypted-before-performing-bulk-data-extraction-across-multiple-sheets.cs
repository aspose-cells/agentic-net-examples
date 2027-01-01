using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate command‑line arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <inputWorkbookPath> [outputFolder]");
            return;
        }

        string inputPath = args[0];
        string outputFolder = args.Length > 1
            ? args[1]
            : Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "Extracted");

        // Verify the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File not found – {inputPath}");
            return;
        }

        try
        {
            // Load the workbook without providing a password
            LoadOptions loadOptions = new LoadOptions(); // default options
            Workbook workbook = new Workbook(inputPath, loadOptions);

            // Check whether the workbook is encrypted via its settings
            if (workbook.Settings.IsEncrypted)
            {
                Console.WriteLine("The workbook is encrypted. Extraction aborted.");
                return;
            }

            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Iterate through all worksheets and extract data to CSV files
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    string sheetName = sheet.Name;
                    string csvFileName = $"{SanitizeFileName(sheetName)}.csv";
                    string csvPath = Path.Combine(outputFolder, csvFileName);

                    using (StreamWriter writer = new StreamWriter(csvPath))
                    {
                        Cells cells = sheet.Cells;
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];
                                string value = cell.StringValue ?? string.Empty;

                                // Escape CSV special characters
                                if (value.Contains("\""))
                                    value = value.Replace("\"", "\"\"");
                                if (value.Contains(",") || value.Contains("\"") || value.Contains("\n"))
                                    value = $"\"{value}\"";

                                writer.Write(value);
                                if (col < maxCol)
                                    writer.Write(",");
                            }
                            writer.WriteLine();
                        }
                    }

                    Console.WriteLine($"Extracted sheet \"{sheetName}\" to \"{csvPath}\".");
                }
                catch (Exception exSheet)
                {
                    Console.WriteLine($"Error extracting sheet \"{sheet.Name}\": {exSheet.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing workbook: {ex.Message}");
        }
    }

    // Helper to make a valid file name from a sheet name
    private static string SanitizeFileName(string name)
    {
        foreach (char invalidChar in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(invalidChar, '_');
        }
        return name;
    }
}