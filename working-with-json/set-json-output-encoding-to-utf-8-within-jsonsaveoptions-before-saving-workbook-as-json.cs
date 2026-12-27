using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsJsonUtf8Example
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Comment");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                // Include characters that require UTF‑8 encoding
                cells["C2"].PutValue("こんにちは世界 🌏");

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue("Привет мир 🚀");

                // -----------------------------------------------------------------
                // 2. Configure JsonSaveOptions (UTF‑8 is the default encoding).
                // -----------------------------------------------------------------
                JsonSaveOptions jsonOptions = new JsonSaveOptions();

                // -----------------------------------------------------------------
                // 3. Save the workbook as a JSON file using the configured options.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "WorkbookOutput.json");
                workbook.Save(outputPath, jsonOptions);

                Console.WriteLine($"Workbook successfully saved as JSON with UTF‑8 encoding to:\n{outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the JSON file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}