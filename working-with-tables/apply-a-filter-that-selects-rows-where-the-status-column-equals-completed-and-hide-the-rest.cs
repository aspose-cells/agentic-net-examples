using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (can be passed as command‑line arguments)
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output_filtered.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

            // Determine the used range
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;      // zero‑based index of last row with data
            int maxCol = cells.MaxDataColumn;   // zero‑based index of last column with data

            // Find the column index of the header named "Status"
            int statusColIndex = -1;
            for (int col = 0; col <= maxCol; col++)
            {
                Cell headerCell = cells[0, col];
                if (headerCell != null && headerCell.Type == CellValueType.IsString)
                {
                    string header = headerCell.StringValue.Trim();
                    if (string.Equals(header, "Status", StringComparison.OrdinalIgnoreCase))
                    {
                        statusColIndex = col;
                        break;
                    }
                }
            }

            if (statusColIndex == -1)
            {
                Console.WriteLine("Error: Could not find a column with header \"Status\".");
                return;
            }

            // Define the autofilter range (including header row)
            string startCell = cells[0, 0].Name; // top‑left cell of the data block
            string endCell = cells[maxRow, maxCol].Name;
            sheet.AutoFilter.Range = $"{startCell}:{endCell}";

            // Apply a simple filter: keep rows where Status = "Completed"
            sheet.AutoFilter.Filter(statusColIndex, "Completed");

            // Refresh the filter to make the changes effective
            sheet.AutoFilter.Refresh();

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Filter applied successfully. Result saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}