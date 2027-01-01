using System;
using Aspose.Cells;

namespace HideColumnsAndExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "HiddenColumnsWorkbook.xlsx";

            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // 2. Populate some sample data (optional, just for demonstration)
                Cells cells = sheet.Cells;
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 12; col++)
                    {
                        cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // 3. Hide columns with indexes 5 to 9 (i.e., columns F to J)
                // The HideColumn method accepts only the column index.
                for (int colIndex = 5; colIndex <= 9; colIndex++)
                {
                    cells.HideColumn(colIndex);
                }

                // 4. Save the workbook – hidden columns are preserved in the saved file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Columns 5 to 9 (F‑J) are hidden and will remain hidden when the file is opened.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}