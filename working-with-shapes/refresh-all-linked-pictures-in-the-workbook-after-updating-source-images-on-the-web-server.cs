using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the workbook that contains linked pictures.
        // Ensure the workbook has pictures linked to external URLs (e.g., http://example.com/image.png).
        string inputFile = "LinkedPictures.xlsx";

        // Path where the refreshed workbook will be saved.
        string outputFile = "LinkedPictures_Refreshed.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException.
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Input file not found: {inputFile}");
            return;
        }

        try
        {
            // (Optional) Load your Aspose.Cells license if you have one.
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);

            // Refresh all linked objects (including linked pictures) in the workbook.
            workbook.RefreshAll();

            // Recalculate formulas that may depend on refreshed data.
            workbook.CalculateFormula();

            // Save the workbook with the refreshed images.
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook refreshed and saved to: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while refreshing linked pictures:");
            Console.WriteLine(ex.Message);
        }
    }
}