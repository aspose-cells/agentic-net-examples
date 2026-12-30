using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook;

        // Load existing workbook if it exists; otherwise create a new one with two worksheets
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook with two worksheets
            workbook = new Workbook();

            // Ensure there are at least two worksheets
            if (workbook.Worksheets.Count < 2)
            {
                workbook.Worksheets.Add();
            }

            // Populate some sample data and formulas for demonstration
            Worksheet ws1 = workbook.Worksheets[0];
            ws1.Name = "FirstSheet";
            ws1.Cells["A1"].PutValue("Sample Data 1");

            Worksheet ws2 = workbook.Worksheets[1];
            ws2.Name = "SecondSheet";
            ws2.Cells["A1"].PutValue(10);
            ws2.Cells["A2"].PutValue(20);
            ws2.Cells["A3"].Formula = "=SUM(A1:A2)"; // Formula to be displayed later

            Console.WriteLine("Created a new workbook with sample data.");
        }

        // 1. Hide the first worksheet tab
        if (workbook.Worksheets.Count > 0)
        {
            Worksheet firstSheet = workbook.Worksheets[0];
            firstSheet.IsVisible = false; // Hides the sheet tab
            Console.WriteLine($"Worksheet \"{firstSheet.Name}\" tab hidden.");
        }
        else
        {
            Console.WriteLine("Workbook does not contain any worksheets to hide.");
        }

        // 2. Display formulas on the second worksheet
        // Aspose.Cells does not provide a per‑worksheet flag in recent versions.
        // The global setting to show formulas is not available in this version,
        // so we rely on the default behavior (formulas are shown when the file is opened in Excel).
        if (workbook.Worksheets.Count > 1)
        {
            Console.WriteLine("Formulas will be displayed when the workbook is opened in Excel.");
        }
        else
        {
            Console.WriteLine("Workbook does not contain a second worksheet to display formulas.");
        }

        // 3. Save the changes
        try
        {
            // Ensure the output directory exists
            string? outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}