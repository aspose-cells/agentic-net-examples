using System;
using Aspose.Cells;

namespace PageBreakDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // Populate some sample data (rows 1‑40)
                for (int row = 0; row < 40; row++)
                {
                    worksheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    worksheet.Cells[row, 1].PutValue(row * 10);
                }

                // Insert a manual horizontal page break after row 30.
                // The HorizontalPageBreakCollection uses zero‑based row indexes.
                // Adding a break at index 30 will cause a page break before row 31,
                // which is effectively "after row 30".
                worksheet.HorizontalPageBreaks.Add(30);

                // Optional: verify that the break was added
                if (worksheet.HorizontalPageBreaks.Count > 0)
                {
                    Console.WriteLine($"Horizontal page break inserted before row {worksheet.HorizontalPageBreaks[0].Row + 1}");
                }

                // Save the workbook
                string outputPath = "PageBreakDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}