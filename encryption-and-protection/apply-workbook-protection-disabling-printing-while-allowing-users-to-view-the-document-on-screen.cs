using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // Example content – optional
            workbook.Worksheets[0].Cells["A1"].PutValue("Sample data");

            // Protect the workbook with a password.
            // ProtectionType.All disables all actions, including printing, by default.
            string password = "SecurePassword123";
            workbook.Protect(ProtectionType.All, password);

            // Save the protected workbook
            string outputPath = "ProtectedWorkbook.xlsx";
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            // Log or handle exceptions as needed
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}