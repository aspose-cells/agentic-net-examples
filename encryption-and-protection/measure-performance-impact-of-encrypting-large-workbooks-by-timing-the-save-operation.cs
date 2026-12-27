using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        var workbook = new Workbook();
        var sheet = workbook.Worksheets[0];

        // Populate the workbook with a large amount of data (e.g., 100,000 rows × 50 columns)
        int rows = 100_000;
        int cols = 50;
        for (int i = 0; i < rows; i++)
        {
            for (int j = 0; j < cols; j++)
            {
                sheet.Cells[i, j].PutValue($"R{i}C{j}");
            }
        }

        // Apply encryption by setting a password
        workbook.Settings.Password = "SecretPassword";

        // Measure the time taken to save the encrypted workbook
        var stopwatch = Stopwatch.StartNew();
        workbook.Save("EncryptedLargeWorkbook.xlsx", SaveFormat.Xlsx);
        stopwatch.Stop();

        Console.WriteLine($"Time to save encrypted workbook: {stopwatch.ElapsedMilliseconds} ms");
    }
}