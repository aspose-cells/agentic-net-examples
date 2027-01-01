using System;
using Aspose.Cells;

namespace CustomErrorHandlerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "CustomErrorHandlerResult.xlsx";
            const string placeholderText = "Not Available";

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data.
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);

                // Formula that will produce #N/A (lookup a non‑existent value).
                cells["A4"].PutValue("Lookup");
                cells["B4"].Formula = "=VLOOKUP(\"Banana\",A2:B3,2,FALSE)";

                // Calculate all formulas.
                workbook.CalculateFormula();

                // Replace any error result (e.g., #N/A) with the placeholder text.
                Cell resultCell = cells["B4"];
                if (resultCell.Type == CellValueType.IsError)
                {
                    resultCell.PutValue(placeholderText);
                }

                // Display the result.
                Console.WriteLine("Cell B4 after applying custom error handling:");
                Console.WriteLine($"Value: {cells["B4"].StringValue}");

                // Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Keep the console window open when run outside an IDE.
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}