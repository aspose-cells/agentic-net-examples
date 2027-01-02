using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output audit file path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.txt>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Open the audit file for writing (overwrite if exists)
            using (StreamWriter writer = new StreamWriter(outputPath, false))
            {
                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    writer.WriteLine($"Worksheet: {sheet.Name}");
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning empty rows/columns
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip null cells or cells with no value
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            string address = cell.Name;                     // e.g., "A1"
                            string type = cell.Type.ToString();             // enum name
                            string value = GetCellValueAsString(cell);      // formatted value

                            writer.WriteLine($"{address}\t{type}\t{value}");
                        }
                    }

                    writer.WriteLine(); // Blank line to separate worksheets
                }
            }

            Console.WriteLine($"Audit log successfully written to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during processing: {ex.Message}");
        }
    }

    // Helper to convert a cell's content to a readable string based on its type
    private static string GetCellValueAsString(Cell cell)
    {
        try
        {
            switch (cell.Type)
            {
                case CellValueType.IsString:
                    return cell.StringValue;
                case CellValueType.IsNumeric:
                    return cell.DoubleValue.ToString();
                case CellValueType.IsBool:
                    return cell.BoolValue.ToString();
                case CellValueType.IsDateTime:
                    return cell.DateTimeValue.ToString("o"); // ISO 8601 format
                default:
                    // For formula cells and other types, return the evaluated result if available
                    return cell.Value?.ToString() ?? string.Empty;
            }
        }
        catch
        {
            // In case of unexpected errors, return an empty string
            return string.Empty;
        }
    }
}