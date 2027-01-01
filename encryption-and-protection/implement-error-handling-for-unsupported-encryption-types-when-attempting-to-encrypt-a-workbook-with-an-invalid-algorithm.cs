using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook(); // {CreateWorkbook}

            // Add sample data
            workbook.Worksheets[0].Cells["A1"].PutValue("Sample Data");

            // Protect the workbook with a password (file encryption not available in this version)
            workbook.Protect(ProtectionType.All, "MyPassword");

            // Define the output file path
            string outputPath = "EncryptedWorkbook.xlsx";

            // Ensure the directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            try
            {
                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx); // {SaveWorkbook}
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Handle errors that occur during saving
                Console.WriteLine("Error: Failed to save the workbook.");
                Console.WriteLine($"Exception details: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            // General exception handling for unexpected errors
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}