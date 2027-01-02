using System;
using System.IO;
using Aspose.Cells;

namespace ExportActiveWorksheetToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Adjust these paths as needed. The input file must exist.
            // -----------------------------------------------------------------
            string inputFilePath = "input.xlsx";
            string outputFilePath = "active_worksheet.json";

            // Validate input file existence
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputFilePath);

                // Ensure the workbook has at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.Error.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Get the active worksheet
                int activeIndex = workbook.Worksheets.ActiveSheetIndex;
                Worksheet activeSheet = workbook.Worksheets[activeIndex];

                // Create a new workbook containing only the active worksheet
                Workbook singleSheetWorkbook = new Workbook();
                singleSheetWorkbook.Worksheets.Clear(); // remove default sheet
                Worksheet newSheet = singleSheetWorkbook.Worksheets.Add(activeSheet.Name);
                newSheet.Copy(activeSheet);

                // Create JSON save options (default settings)
                JsonSaveOptions jsonOptions = new JsonSaveOptions();

                // Save the active worksheet to JSON
                singleSheetWorkbook.Save(outputFilePath, jsonOptions);

                Console.WriteLine("Successfully exported the active worksheet to JSON:");
                Console.WriteLine($"  Input workbook : {Path.GetFullPath(inputFilePath)}");
                Console.WriteLine($"  Output JSON    : {Path.GetFullPath(outputFilePath)}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while exporting to JSON:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}