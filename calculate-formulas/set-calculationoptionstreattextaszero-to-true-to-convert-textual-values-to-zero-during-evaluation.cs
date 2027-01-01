using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Determine input workbook path
            string inputPath = "input.xlsx";
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new blank workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a blank workbook
            }

            // NOTE: The TreatTextAsZero option is not available in the current Aspose.Cells version.
            // If using a newer version that supports it, uncomment the following line:
            // workbook.Settings.CalcEngineSettings.TreatTextAsZero = true;

            // Save the workbook to the output file
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}