using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Json;

namespace AsposeCellsJsonExample
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.json";

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data.
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    workbook = new Workbook();

                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Header
                    cells["A1"].PutValue("ID");
                    cells["B1"].PutValue("Name");
                    cells["C1"].PutValue("Score");

                    // Data rows (with intentional empty rows)
                    cells["A2"].PutValue(1);
                    cells["B2"].PutValue("Alice");
                    cells["C2"].PutValue(85);

                    // Empty row (row 3) – left blank

                    cells["A4"].PutValue(2);
                    cells["B4"].PutValue("Bob");
                    cells["C4"].PutValue(92);

                    // Empty row (row 5) – left blank

                    cells["A6"].PutValue(3);
                    cells["B6"].PutValue("Charlie");
                    cells["C6"].PutValue(78);
                }

                // Configure JSON save options.
                // The default behavior excludes empty rows/columns when ExportDataOnly is true.
                // In versions where ExportDataOnly is unavailable, the default export already omits empty rows.
                JsonSaveOptions jsonOptions = new JsonSaveOptions();

                // Save the workbook as JSON.
                workbook.Save(outputFile, jsonOptions);

                Console.WriteLine($"Workbook successfully saved to JSON file \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}