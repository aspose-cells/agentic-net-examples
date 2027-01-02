using System;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsJsonUtf8Example
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Populate the first worksheet with sample data
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Description");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue("Red fruit – 甜的"); // includes non‑ASCII characters

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue("Yellow fruit – 甘い");

                // Create JsonSaveOptions (UTF‑8 is the default encoding for JSON)
                JsonSaveOptions jsonOptions = new JsonSaveOptions();

                // Define the output file path
                string outputPath = "WorkbookOutput.json";

                // Save the workbook as JSON using the configured options
                workbook.Save(outputPath, jsonOptions);

                Console.WriteLine($"Workbook successfully saved as JSON to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while saving the workbook as JSON:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}