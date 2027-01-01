using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                var workbook = new Workbook();

                // Add sample worksheets (optional, for demonstration)
                workbook.Worksheets.Add("Sheet1");
                workbook.Worksheets.Add("Sheet2");

                // Protect the workbook structure with a password.
                // This prevents adding, deleting, or moving sheets.
                workbook.Protect(ProtectionType.Structure, "MyPassword");

                // Aspose.Cells does not expose a property to allow renaming
                // while the structure is protected. The protection applied above
                // is the closest achievable behavior.

                // Define the output file path
                string outputPath = "ProtectedWorkbook.xlsx";

                // Save the protected workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}