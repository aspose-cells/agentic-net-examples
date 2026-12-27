using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing; // Required for Picture and PlacementType

namespace MergeWorkbooksWithLogo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration - adjust these paths as needed.
            // -----------------------------------------------------------------
            // List of source Excel files to be merged.
            string[] sourceFiles = new string[]
            {
                "Data1.xlsx",
                "Data2.xlsx",
                "Data3.xlsx"
            };

            // Path to the company logo image (PNG, JPEG, BMP, etc.).
            string logoImagePath = "CompanyLogo.png";

            // Path for the merged workbook output.
            string outputFilePath = "MergedWorkbook_With_Logo.xlsx";

            // -----------------------------------------------------------------
            // Validate inputs.
            // -----------------------------------------------------------------
            try
            {
                // Verify that each source file exists.
                foreach (var file in sourceFiles)
                {
                    if (!File.Exists(file))
                    {
                        Console.Error.WriteLine($"Error: Source file not found -> {file}");
                        return;
                    }
                }

                // Verify that the logo image exists.
                if (!File.Exists(logoImagePath))
                {
                    Console.Error.WriteLine($"Error: Logo image not found -> {logoImagePath}");
                    return;
                }

                // -----------------------------------------------------------------
                // Create a destination workbook that will hold the merged content.
                // -----------------------------------------------------------------
                // Start with an empty workbook (no default worksheet).
                Workbook mergedWorkbook = new Workbook();
                mergedWorkbook.Worksheets.Clear(); // Remove the automatically created empty sheet.

                // -----------------------------------------------------------------
                // Merge each source workbook into the destination workbook.
                // -----------------------------------------------------------------
                foreach (var srcPath in sourceFiles)
                {
                    Console.WriteLine($"Loading source workbook: {srcPath}");
                    Workbook srcWorkbook = new Workbook(srcPath);

                    // Copy each worksheet from the source workbook.
                    foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
                    {
                        // AddCopy expects the source sheet name, not the Worksheet object.
                        int newIndex = mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                        Console.WriteLine($"  Copied worksheet: {srcSheet.Name} (new index {newIndex})");
                    }
                }

                // Ensure there is at least one worksheet after merging.
                if (mergedWorkbook.Worksheets.Count == 0)
                {
                    mergedWorkbook.Worksheets.Add("Sheet1");
                }

                // -----------------------------------------------------------------
                // Insert the company logo into the first worksheet of the merged workbook.
                // -----------------------------------------------------------------
                Worksheet firstSheet = mergedWorkbook.Worksheets[0];
                Console.WriteLine($"Inserting logo into worksheet: {firstSheet.Name}");

                // Add the picture at the top‑left corner (row 0, column 0).
                // The Add method returns the index of the newly added picture.
                int pictureIndex = firstSheet.Pictures.Add(0, 0, logoImagePath);

                // Adjust picture properties (size, placement, etc.).
                Picture logoPicture = firstSheet.Pictures[pictureIndex];
                logoPicture.Placement = PlacementType.FreeFloating; // Allows moving independently of cells.

                // Example: Resize the picture to approximately 150x150 pixels.
                // Width and Height are integers (points). 150 pixels at 96 DPI ≈ 112.5 points.
                logoPicture.Width = (int)112.5;
                logoPicture.Height = (int)112.5;

                // -----------------------------------------------------------------
                // Save the merged workbook with the logo.
                // -----------------------------------------------------------------
                mergedWorkbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved successfully to: {outputFilePath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}