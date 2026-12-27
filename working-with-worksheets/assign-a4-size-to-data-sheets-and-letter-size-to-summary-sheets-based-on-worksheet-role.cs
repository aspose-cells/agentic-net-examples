using System;
using Aspose.Cells;

namespace WorksheetPageSetupDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Try to load an existing workbook; if it does not exist, create a new one with sample sheets
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    // Remove the default sheet and add our own samples
                    workbook.Worksheets.Clear();

                    // Add data sheets
                    Worksheet dataSheet1 = workbook.Worksheets.Add("DataSheet1");
                    Worksheet dataSheet2 = workbook.Worksheets.Add("DataSheet2");

                    // Add a summary sheet
                    Worksheet summarySheet = workbook.Worksheets.Add("SummarySheet");

                    // Populate some dummy data (optional)
                    dataSheet1.Cells["A1"].PutValue("Data Sheet 1 Header");
                    dataSheet2.Cells["A1"].PutValue("Data Sheet 2 Header");
                    summarySheet.Cells["A1"].PutValue("Summary Header");

                    Console.WriteLine("Created a new workbook with sample worksheets.");
                }

                // Iterate through all worksheets and assign paper sizes based on role
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine role by worksheet name (case‑insensitive)
                    string name = sheet.Name?.Trim() ?? string.Empty;
                    bool isDataSheet = name.IndexOf("data", StringComparison.OrdinalIgnoreCase) >= 0;
                    bool isSummarySheet = name.IndexOf("summary", StringComparison.OrdinalIgnoreCase) >= 0;

                    if (isDataSheet)
                    {
                        sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                        Console.WriteLine($"Worksheet \"{name}\" identified as Data sheet – set PaperSize to A4.");
                    }
                    else if (isSummarySheet)
                    {
                        sheet.PageSetup.PaperSize = PaperSizeType.PaperLetter;
                        Console.WriteLine($"Worksheet \"{name}\" identified as Summary sheet – set PaperSize to Letter.");
                    }
                    else
                    {
                        // Default handling – keep workbook default or set to A4 as a safe fallback
                        sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                        Console.WriteLine($"Worksheet \"{name}\" role unknown – defaulting PaperSize to A4.");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Log the exception details – do not hide failures
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.ExitCode = 1;
            }
        }
    }
}