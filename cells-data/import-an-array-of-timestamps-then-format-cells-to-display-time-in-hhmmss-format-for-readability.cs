using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Define an array of timestamps (DateTime values).
            DateTime[] timestamps = new DateTime[]
            {
                new DateTime(2023, 1, 1, 8, 15, 30),
                new DateTime(2023, 1, 1, 12, 0, 0),
                new DateTime(2023, 1, 1, 15, 45, 15),
                new DateTime(2023, 1, 1, 20, 30, 45),
                DateTime.Now, // current time
                DateTime.Now.AddHours(2).AddMinutes(5).AddSeconds(10)
            };

            // 3. Write the timestamps into column A (zero‑based index).
            for (int i = 0; i < timestamps.Length; i++)
            {
                // PutValue automatically stores the value as a DateTime.
                cells[i, 0].PutValue(timestamps[i]);
            }

            // 4. Create a style with the desired time format "HH:mm:ss".
            Style timeStyle = workbook.CreateStyle();
            // Custom format string – Aspose.Cells uses the same format codes as Excel.
            timeStyle.Custom = "hh:mm:ss";

            // 5. Apply the style to the range that contains the timestamps.
            // Define the range: from A1 to A{timestamps.Length}
            int firstRow = 0;
            int lastRow = timestamps.Length - 1;
            int firstColumn = 0;
            int lastColumn = 0;

            // Apply the style to each cell in the range.
            for (int row = firstRow; row <= lastRow; row++)
            {
                cells[row, firstColumn].SetStyle(timeStyle);
            }

            // 6. Optionally, adjust column width for better readability.
            sheet.AutoFitColumn(firstColumn);

            // 7. Save the workbook to a file.
            string outputPath = "Timestamps.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}