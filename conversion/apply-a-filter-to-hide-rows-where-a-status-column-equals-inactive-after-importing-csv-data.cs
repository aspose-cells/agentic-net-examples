// Title: Apply an AutoFilter in C# to hide rows with Status = 'Inactive' after importing a CSV using Aspose.Cells
// Common Searches: c# aspocells load csv file and hide rows where status column equals inactive | how to set a custom AutoFilter to exclude 'Inactive' rows in Aspose.Cells .NET | using Aspose.Cells to apply NotEqual filter on a CSV column in C# | programmatically define AutoFilter range for imported CSV with Aspose.Cells | filter out rows with specific column value after loading CSV into workbook using Aspose.Cells
// Tags: Aspose.Cells CSV AutoFilter C# | custom NotEqual filter Aspose.Cells | set AutoFilter range programmatically Aspose.Cells | exclude inactive status rows Excel .NET | load CSV into workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads a CSV file into an Aspose.Cells Workbook, identifies the 'Status' column, sets an AutoFilter over the used range, applies a custom NotEqual filter to hide rows where Status is 'Inactive', refreshes the filter, and saves the filtered data as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Input CSV file path (change as needed)
        string csvPath = "data.csv";
        // Output workbook path
        string outputPath = "filtered_output.xlsx";

        if (!File.Exists(csvPath))
        {
            Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
            return;
        }

        try
        {
            // Load CSV into a workbook. Aspose.Cells automatically detects CSV format.
            // Using LoadOptions to be explicit.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
            Workbook workbook = new Workbook(csvPath, loadOptions);

            // Get the first worksheet (the CSV data is loaded into the first sheet)
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the column index of the "Status" header (case‑insensitive)
            int statusColumnIndex = -1;
            Cells cells = sheet.Cells;
            int headerRow = 0; // Assuming first row contains headers
            int maxColumn = cells.MaxDataColumn;

            for (int col = 0; col <= maxColumn; col++)
            {
                string header = cells[headerRow, col].StringValue?.Trim();
                if (!string.IsNullOrEmpty(header) && header.Equals("Status", StringComparison.OrdinalIgnoreCase))
                {
                    statusColumnIndex = col;
                    break;
                }
            }

            if (statusColumnIndex == -1)
            {
                Console.WriteLine("Error: Could not find a column named 'Status' in the CSV header row.");
                return;
            }

            // Define the range for the AutoFilter (from A1 to the bottom‑right used cell)
            int lastRow = cells.MaxDataRow;
            int lastCol = cells.MaxDataColumn;
            string startCell = CellsHelper.CellIndexToName(0, 0); // A1
            string endCell = CellsHelper.CellIndexToName(lastRow, lastCol);
            sheet.AutoFilter.Range = $"{startCell}:{endCell}";

            // Apply a custom filter to hide rows where Status = "Inactive"
            // Show rows where Status is NOT equal to "Inactive"
            sheet.AutoFilter.Custom(statusColumnIndex, FilterOperatorType.NotEqual, "Inactive");

            // Refresh the filter to apply changes
            sheet.AutoFilter.Refresh();

            // Save the filtered workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Filter applied successfully. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
