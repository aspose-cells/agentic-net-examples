// Title: C# – Load a CSV with Aspose.Cells, apply an AutoFilter to hide rows where Status = "Inactive", and save as XLSX
// Common Searches: how to apply a NotEqual AutoFilter on a column after loading CSV with Aspose.Cells in C# | Aspose.Cells hide rows where column value is Inactive during CSV to XLSX conversion | C# code to set AutoFilter range and filter out rows with Status = Inactive using Aspose.Cells | filter rows by status column after importing CSV with Aspose.Cells .NET | apply custom AutoFilter NotEqual operator on CSV data in Aspose.Cells
// Tags: Aspose.Cells AutoFilter NotEqual C# | CSV to XLSX conversion with row filtering Aspose.Cells | hide rows by column value Aspose.Cells .NET | set AutoFilter range programmatically Aspose.Cells | filter inactive status rows Aspose.Cells workbook

using System;
using System.IO;
using Aspose.Cells;

// The example loads a CSV file into an Aspose.Cells workbook, determines the data range, finds the "Status" column, applies a custom AutoFilter that hides rows where the status equals "Inactive", refreshes the filter, and saves the filtered result as an XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputCsvPath> <outputXlsxPath>");
            return;
        }

        string inputCsvPath = args[0];
        string outputXlsxPath = args[1];

        if (!File.Exists(inputCsvPath))
        {
            Console.WriteLine($"Error: Input file \"{inputCsvPath}\" does not exist.");
            return;
        }

        try
        {
            // Load CSV file into a workbook.
            // Aspose.Cells can directly load CSV using the Workbook constructor.
            // The default load options treat the first row as data; we will later set the header row.
            Workbook workbook = new Workbook(inputCsvPath, new LoadOptions(LoadFormat.Csv));

            // Work with the first worksheet (assuming CSV data is loaded there)
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used range to apply the AutoFilter.
            // This includes all rows and columns that contain data.
            int maxRow = cells.MaxDataRow;      // zero‑based index of the last row with data
            int maxCol = cells.MaxDataColumn;   // zero‑based index of the last column with data

            // Build the range string (e.g., "A1:D10")
            string startCell = cells[0, 0].Name; // top‑left cell (always A1)
            string endCell = cells[maxRow, maxCol].Name;
            string filterRange = $"{startCell}:{endCell}";
            worksheet.AutoFilter.Range = filterRange;

            // Locate the column index of the header named "Status"
            int statusColumnIndex = -1;
            for (int col = 0; col <= maxCol; col++)
            {
                string header = cells[0, col].StringValue?.Trim();
                if (string.Equals(header, "Status", StringComparison.OrdinalIgnoreCase))
                {
                    statusColumnIndex = col;
                    break;
                }
            }

            if (statusColumnIndex == -1)
            {
                Console.WriteLine("Error: Could not find a column with header \"Status\".");
                return;
            }

            // Apply a custom filter to hide rows where Status = "Inactive".
            // We keep rows where Status is NOT equal to "Inactive".
            // AutoFilter.Custom(int columnIndex, FilterOperatorType filterOperator, string criteria)
            worksheet.AutoFilter.Custom(statusColumnIndex, FilterOperatorType.NotEqual, "Inactive");

            // Refresh the filter to apply it.
            worksheet.AutoFilter.Refresh();

            // Save the workbook to the desired output format (XLSX)
            workbook.Save(outputXlsxPath, SaveFormat.Xlsx);

            Console.WriteLine($"Filter applied successfully. Output saved to \"{outputXlsxPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
