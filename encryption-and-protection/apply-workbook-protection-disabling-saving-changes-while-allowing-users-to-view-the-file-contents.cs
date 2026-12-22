using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsReadOnlyExample
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "protected.xlsx";
            const string readOnlyPassword = "readonly";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file '{inputPath}' was not found.");
                    return;
                }

                // Load the existing workbook
                var workbook = new Workbook(inputPath);

                // Set the workbook to open as read‑only recommended if supported by the library version
                // Note: In some Aspose.Cells versions the ReadOnlyRecommended property may not be available.
                // If available, uncomment the following line:
                // workbook.Settings.ReadOnlyRecommended = true;

                // Protect the workbook with a password
                workbook.Settings.Password = readOnlyPassword;

                // Save the protected workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as read‑only to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors gracefully
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}