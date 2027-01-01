using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = CreateSampleWorkbook();
                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a sample workbook in memory.");
            }

            // Create a style that mimics the built‑in Hyperlink style (blue, single underline)
            Style hyperlinkStyle = workbook.CreateStyle();
            hyperlinkStyle.Font.Color = Color.Blue;
            hyperlinkStyle.Font.Underline = FontUnderlineType.Single;

            // Simple regex to identify URLs
            Regex urlRegex = new Regex(@"^https?://", RegexOptions.IgnoreCase);

            // Iterate through all worksheets and cells
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString)
                        {
                            string text = cell.StringValue?.Trim();
                            if (!string.IsNullOrEmpty(text) && urlRegex.IsMatch(text))
                            {
                                // Apply hyperlink visual style
                                cell.SetStyle(hyperlinkStyle);

                                try
                                {
                                    // Add a clickable hyperlink
                                    sheet.Hyperlinks.Add(row, col, 1, 1, text);
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"Failed to add hyperlink at ({row},{col}): {ex.Message}");
                                }
                            }
                        }
                    }
                }
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with hyperlink styling applied to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Creates a sample workbook containing some data with URLs.
    /// This method is used only when the specified input file does not exist.
    /// </summary>
    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Sample data
        ws.Cells["A1"].PutValue("Name");
        ws.Cells["B1"].PutValue("Website");
        ws.Cells["A2"].PutValue("Aspose");
        ws.Cells["B2"].PutValue("https://www.aspose.com");
        ws.Cells["A3"].PutValue("GitHub");
        ws.Cells["B3"].PutValue("https://github.com/aspose");
        ws.Cells["A4"].PutValue("Non‑URL");
        ws.Cells["B4"].PutValue("Just some text");

        return wb;
    }
}