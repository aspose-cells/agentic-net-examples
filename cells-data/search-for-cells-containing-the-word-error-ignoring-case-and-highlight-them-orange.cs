// Title: How to highlight Excel cells that contain the word “error” (case‑insensitive) with an orange background using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# find cells containing 'error' ignoring case and set background color | C# code to apply orange fill to Excel cells that include the word error with Aspose.Cells | Search worksheet for keyword error case insensitive and highlight in Aspose.Cells .NET | Iterate used range and change cell style based on text content in Aspose.Cells | Create sample workbook and highlight error messages using Aspose.Cells for .NET
// Tags: case-insensitive keyword search in Excel cells Aspose.Cells | apply orange background style to cells based on content Aspose.Cells | iterate used range cells and modify style .NET | highlight error messages in workbook using Aspose.Cells | set cell foreground color programmatically Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example loads an Excel workbook (or creates a sample one if the file is missing), iterates through each worksheet's used range, checks each cell's text for the word "error" without regard to case, and applies an orange solid background style to matching cells before saving the modified workbook.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // If an input path is supplied via command line, use it
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            inputPath = args[0];
        }

        Workbook workbook = null;

        try
        {
            // Try to load the workbook from the specified file
            workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
        }
        catch (Exception ex)
        {
            // If loading fails (e.g., file not found), create a sample workbook
            Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
            Console.WriteLine("Creating a sample workbook with test data.");

            workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            // Populate some cells with various text, some containing the word "error"
            sheet.Cells["A1"].PutValue("Status");
            sheet.Cells["B1"].PutValue("Message");
            sheet.Cells["A2"].PutValue("OK");
            sheet.Cells["B2"].PutValue("All systems operational");
            sheet.Cells["A3"].PutValue("FAIL");
            sheet.Cells["B3"].PutValue("Error: Disk not found");
            sheet.Cells["A4"].PutValue("WARN");
            sheet.Cells["B4"].PutValue("Potential error in configuration");
            sheet.Cells["A5"].PutValue("INFO");
            sheet.Cells["B5"].PutValue("No issues detected");
        }

        // Process each worksheet in the workbook
        foreach (Worksheet worksheet in workbook.Worksheets)
        {
            Cells cells = worksheet.Cells;

            // Determine the used range to limit iteration
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null || cell.Type == CellValueType.IsNull)
                        continue;

                    // Retrieve the cell's string representation
                    string cellText = cell.StringValue ?? string.Empty;

                    // Check for the word "error" ignoring case
                    if (cellText.IndexOf("error", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Get the current style, modify background to orange
                        Style style = cell.GetStyle();
                        style.ForegroundColor = Color.Orange;
                        style.Pattern = BackgroundType.Solid;
                        cell.SetStyle(style);
                    }
                }
            }
        }

        try
        {
            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with highlighted cells to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
