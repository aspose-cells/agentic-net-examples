using System;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and add some data
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Cells["A1"].PutValue("Sample Text");
        ws.Cells["B1"].PutValue(42);

        // Encrypt the workbook with a password
        wb.Settings.Password = "MySecretPassword";

        // Save the encrypted workbook to disk
        string filePath = "EncryptedWorkbook.xlsx";
        wb.Save(filePath, SaveFormat.Xlsx);

        // Measure the time required to open the encrypted workbook
        Stopwatch stopwatch = new Stopwatch();
        stopwatch.Start();

        // Load the workbook using the password (headless, no UI)
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
        loadOptions.Password = "MySecretPassword";
        Workbook loadedWb = new Workbook(filePath, loadOptions);

        stopwatch.Stop();

        // Output the elapsed time in milliseconds
        Console.WriteLine($"Time to open encrypted workbook: {stopwatch.ElapsedMilliseconds} ms");
    }
}