// Title: How to create a new Excel workbook and encrypt it with AES‑256 and a custom password using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells encrypt new workbook with AES-256 and password | Set password protection and strong encryption on an XLSX file using Aspose.Cells .NET | Apply StrongCryptographicProvider encryption option in Aspose.Cells C# example | Save an encrypted Excel workbook with custom password using Aspose.Cells API | Programmatically encrypt a workbook with AES-256 in Aspose.Cells for .NET
// Tags: Aspose.Cells AES-256 workbook encryption | C# set workbook password Aspose.Cells | StrongCryptographicProvider encryption option | Save encrypted XLSX with Aspose.Cells | Workbook.Settings.Password usage

using System;
using Aspose.Cells;

namespace EncryptWorkbookDemo
{
    // The example creates a new Workbook, adds sample data, calculates formulas, assigns a custom opening password via Workbook.Settings.Password, applies AES‑256 encryption using SetEncryptionOptions with StrongCryptographicProvider, and saves the file as an encrypted XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputFile = "EncryptedWorkbook.xlsx";
            const string password = "MyStrongPassword123!";

            try
            {
                // 1. Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // 2. Add some sample data to the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.25);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.95);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // 3. Set the password for opening the workbook
                workbook.Settings.Password = password;

                // 4. Apply AES‑256 encryption
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

                // 5. Save the encrypted workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully created, encrypted with AES‑256, and saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during creation, encryption, or saving
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
