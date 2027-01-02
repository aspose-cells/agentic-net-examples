using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsDateImportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // 2. Add a new worksheet to the workbook
                int newSheetIndex = workbook.Worksheets.Add();
                Worksheet worksheet = workbook.Worksheets[newSheetIndex];
                worksheet.Name = "DateSheet";

                // 3. Prepare an array of DateTime values
                DateTime[] dateArray = new DateTime[]
                {
                    DateTime.Today,
                    DateTime.Today.AddDays(1),
                    DateTime.Today.AddDays(2),
                    DateTime.Today.AddDays(3),
                    DateTime.Today.AddDays(4)
                };

                // 4. Import the dates into the worksheet starting at cell A1
                // Aspose.Cells older versions may not have an ImportArray overload for DateTime,
                // so we insert the values manually.
                for (int i = 0; i < dateArray.Length; i++)
                {
                    worksheet.Cells[i, 0].PutValue(dateArray[i]);
                }

                // 5. Create a style that uses the short date pattern (built‑in number format 14)
                Style shortDateStyle = workbook.CreateStyle();
                shortDateStyle.Number = 14; // built‑in short date format

                // 6. Define a StyleFlag indicating that only the number format should be applied
                StyleFlag flag = new StyleFlag { NumberFormat = true };

                // 7. Apply the style to the range that contains the imported dates
                AsposeRange dateRange = worksheet.Cells.CreateRange(0, 0, dateArray.Length, 1);
                dateRange.ApplyStyle(shortDateStyle, flag);

                // 8. Save the workbook to a file
                string outputPath = "Dates.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}