using System;
using System.IO;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Entry point of the application.
    /// Expects a single argument: the path to the source Excel file.
    /// The program will create a copy of the workbook where every worksheet
    /// that contains more than ten columns will have its first ten columns frozen.
    /// The resulting file is saved alongside the source with the suffix "_frozen.xlsx".
    /// </summary>
    static void Main(string[] args)
    {
        // Validate arguments
        if (args == null || args.Length != 1)
        {
            Console.WriteLine("Usage: Program <source_excel_file_path>");
            return;
        }

        string sourcePath = args[0];

        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Error: File not found - \"{sourcePath}\"");
            return;
        }

        // Determine output path
        string directory = Path.GetDirectoryName(sourcePath) ?? "";
        string filenameWithoutExt = Path.GetFileNameWithoutExtension(sourcePath);
        string outputPath = Path.Combine(directory, $"{filenameWithoutExt}_frozen.xlsx");

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(sourcePath);

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the maximum column index that contains data
                // Cells.MaxDataColumn returns zero‑based index; add 1 for count
                int maxDataColumn = sheet.Cells.MaxDataColumn + 1;

                if (maxDataColumn > 10)
                {
                    // Freeze the first ten columns.
                    // FreezePanes(string cellName, int freezedRows, int freezedColumns)
                    // Using cell "K1" (column 11) as the split point, freeze 0 rows and 10 columns.
                    sheet.FreezePanes("K1", 0, 10);
                    Console.WriteLine($"Applied freeze to worksheet \"{sheet.Name}\" (columns: {maxDataColumn}).");
                }
                else
                {
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has {maxDataColumn} columns – no freeze applied.");
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with freezes applied to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Output full exception details – never hide failures
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.ToString());
        }
    }
}