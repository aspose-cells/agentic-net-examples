using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for FontSetting extension methods

namespace AsposeCellsGetCharactersDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Put a sample text into cell A1.
                const string cellName = "A1";
                const string sampleText = "Hello World";
                worksheet.Cells[cellName].PutValue(sampleText);

                // 3. Retrieve the Cell object for further processing.
                Cell cell = worksheet.Cells[cellName];

                // 4. Obtain a FontSetting for the first word "Hello" (characters 0‑4, length 5)
                //    and apply rich‑text formatting.
                FontSetting helloPortion = cell.Characters(0, 5);
                helloPortion.Font.Color = Color.Red;
                helloPortion.Font.IsBold = true;
                helloPortion.Font.Size = 14;

                // 5. Format the remaining part " World".
                FontSetting worldPortion = cell.Characters(5, sampleText.Length - 5);
                worldPortion.Font.Color = Color.Blue;
                worldPortion.Font.IsItalic = true;
                worldPortion.Font.Size = 12;

                // 6. Save the workbook to verify the changes.
                const string outputPath = "GetCharactersDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rich‑text formatting applied:");
                Console.WriteLine($" - Characters 0‑4 ('Hello') -> Red, Bold, Size 14");
                Console.WriteLine($" - Characters 5‑{sampleText.Length - 1} (' World') -> Blue, Italic, Size 12");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}