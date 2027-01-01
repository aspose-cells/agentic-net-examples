using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are supplied, use them; otherwise use default names in the executable's directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Find the first hidden worksheet.
            Worksheet hiddenSheet = null;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // In Aspose.Cells the visibility is controlled by the IsVisible property.
                // A hidden sheet has IsVisible == false.
                if (!ws.IsVisible)
                {
                    hiddenSheet = ws;
                    break;
                }
            }

            if (hiddenSheet == null)
            {
                Console.WriteLine("No hidden worksheet was found in the workbook.");
            }
            else
            {
                // Unhide the worksheet.
                hiddenSheet.IsVisible = true;

                // Set a new tab color (example: LightSeaGreen).
                hiddenSheet.TabColor = Color.LightSeaGreen;

                Console.WriteLine($"Worksheet \"{hiddenSheet.Name}\" has been unhidden and its tab color set to {hiddenSheet.TabColor}.");
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}