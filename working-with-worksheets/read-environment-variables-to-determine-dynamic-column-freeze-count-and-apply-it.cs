using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Environment variable names
        const string INPUT_PATH_VAR = "INPUT_PATH";
        const string OUTPUT_PATH_VAR = "OUTPUT_PATH";
        const string FREEZE_COLUMNS_VAR = "FREEZE_COLUMNS";

        // Resolve input file path and other variables
        string inputPath = Environment.GetEnvironmentVariable(INPUT_PATH_VAR) ?? string.Empty;
        string outputPath = Environment.GetEnvironmentVariable(OUTPUT_PATH_VAR) ?? string.Empty;
        string freezeColumnsStr = Environment.GetEnvironmentVariable(FREEZE_COLUMNS_VAR) ?? string.Empty;

        // Validate freeze column count
        int freezeColumns = 0;
        if (!string.IsNullOrWhiteSpace(freezeColumnsStr))
        {
            if (!int.TryParse(freezeColumnsStr, out freezeColumns) || freezeColumns < 0)
            {
                Console.WriteLine($"Invalid value for {FREEZE_COLUMNS_VAR}: '{freezeColumnsStr}'. Using 0.");
                freezeColumns = 0;
            }
        }

        Workbook workbook = null;

        // Load existing workbook if a valid path is provided
        if (!string.IsNullOrWhiteSpace(inputPath) && File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook from '{inputPath}': {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a sample workbook when no valid input file is found
            try
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                ws.Cells["A1"].PutValue("Header1");
                ws.Cells["B1"].PutValue("Header2");
                ws.Cells["C1"].PutValue("Header3");

                for (int i = 2; i <= 20; i++)
                {
                    ws.Cells[$"A{i}"].PutValue($"R{i - 1}C1");
                    ws.Cells[$"B{i}"].PutValue($"R{i - 1}C2");
                    ws.Cells[$"C{i}"].PutValue($"R{i - 1}C3");
                }

                Console.WriteLine("Created a new workbook with sample data.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                return;
            }
        }

        // Apply freeze panes based on the column count
        try
        {
            Worksheet firstSheet = workbook.Worksheets[0];

            // Freeze only columns: row index = 0, column index = freezeColumns,
            // freezedRows = 0, freezedColumns = freezeColumns
            firstSheet.FreezePanes(0, freezeColumns, 0, freezeColumns);
            Console.WriteLine($"Applied FreezePanes: frozen columns = {freezeColumns}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error applying FreezePanes: {ex.Message}");
            return;
        }

        // Determine output path if not supplied
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            string baseName = Path.GetFileNameWithoutExtension(string.IsNullOrWhiteSpace(inputPath) ? "output.xlsx" : inputPath);
            outputPath = Path.Combine(Directory.GetCurrentDirectory(), $"{baseName}_Frozen.xlsx");
        }

        // Save the workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}