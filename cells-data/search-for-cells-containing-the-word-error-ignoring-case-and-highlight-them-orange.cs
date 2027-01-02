using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Prepare a reusable style for highlighting cells in orange.
            Style highlightStyle = workbook.CreateStyle();
            highlightStyle.ForegroundColor = Color.Orange;
            highlightStyle.Pattern = BackgroundType.Solid;

            // Iterate through all worksheets in the workbook.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the used range to avoid scanning empty rows/columns.
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // Only process cells that contain a string value.
                        if (cell.Value != null && cell.Type == CellValueType.IsString)
                        {
                            string cellText = cell.StringValue;

                            // Check for the word "error" ignoring case.
                            if (cellText.IndexOf("error", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // Apply the orange highlight style.
                                cell.SetStyle(highlightStyle);
                            }
                        }
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Highlighted file saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}