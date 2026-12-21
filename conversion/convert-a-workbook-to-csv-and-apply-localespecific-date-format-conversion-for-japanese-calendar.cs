// Title: Convert an Excel workbook to CSV while preserving Japanese era date formatting with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to CSV with Japanese era (ggge) date format | How to apply JapaneseCalendar to all date cells before saving as CSV using Aspose.Cells | Set workbook CultureInfo to ja-JP in Aspose.Cells and save as CSV | Convert .xlsx to .csv with custom Japanese date style in C# | Aspose.Cells CSV export Japanese calendar formatting example
// Tags: Japanese era date style ggge年M月d日 CSV export | Workbook CultureInfo ja-JP Aspose.Cells | Apply JapaneseCalendar to date cells Aspose.Cells | Excel to CSV conversion with locale-specific formatting | Aspose.Cells custom date formatting for CSV output

using System;
using System.Globalization;
using Aspose.Cells;

// The C# example loads an .xlsx workbook, sets the workbook's CultureInfo to Japanese (ja-JP) with a JapaneseCalendar, applies a custom era date style (ggge年M月d日) to every DateTime cell across all worksheets, and saves the result as a CSV file using Aspose.Cells.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        const string inputFile = "input.xlsx";
        const string outputFile = "output.csv";

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Configure Japanese locale with JapaneseCalendar
            CultureInfo japaneseCulture = new CultureInfo("ja-JP");
            japaneseCulture.DateTimeFormat.Calendar = new JapaneseCalendar();
            workbook.Settings.CultureInfo = japaneseCulture;

            // Apply Japanese date format to every date cell in every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                foreach (Cell cell in cells)
                {
                    if (cell.Type == CellValueType.IsDateTime)
                    {
                        // Japanese era format: e.g., "R3年4月5日"
                        Style style = cell.GetStyle();
                        style.Custom = "ggge年M月d日";
                        cell.SetStyle(style);
                    }
                }
            }

            // Save the workbook as CSV
            workbook.Save(outputFile, SaveFormat.Csv);

            Console.WriteLine($"Workbook successfully converted to CSV with Japanese date formatting: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
