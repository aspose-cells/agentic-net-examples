using System;
using Aspose.Cells;

namespace WorksheetPaperSizeLogger
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect a single argument: the path to the Excel file.
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: WorksheetPaperSizeLogger <excel-file-path>");
                return;
            }

            string filePath = args[0];

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(filePath);

                // Iterate through all worksheets and log the automatic paper size status.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    // The PageSetup class provides the IsAutomaticPaperSize property.
                    bool isAutomatic = sheet.PageSetup.IsAutomaticPaperSize;

                    Console.WriteLine($"Worksheet \"{sheet.Name}\": Automatic Paper Size = {isAutomatic}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}