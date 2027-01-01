using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for OleObject

namespace RefreshLinkedOleObjects
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook that contains linked OLE objects.
            // Replace with an actual file path on your machine.
            string inputPath = "input.xlsx";

            // Path where the refreshed workbook will be saved.
            string outputPath = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all OLE objects on the worksheet.
                    for (int i = 0; i < sheet.OleObjects.Count; i++)
                    {
                        OleObject ole = sheet.OleObjects[i];

                        // Process only linked OLE objects.
                        if (ole.IsLink)
                        {
                            string sourcePath = ole.ObjectSourceFullName;

                            if (string.IsNullOrEmpty(sourcePath))
                            {
                                Console.WriteLine($"Warning: OLE object at index {i} on sheet \"{sheet.Name}\" has no source path.");
                                continue;
                            }

                            if (!File.Exists(sourcePath))
                            {
                                Console.WriteLine($"Warning: Source file \"{sourcePath}\" for OLE object at index {i} on sheet \"{sheet.Name}\" not found.");
                                continue;
                            }

                            try
                            {
                                // Aspose.Cells does not provide a direct UpdateLink method for OleObject.
                                // As a workaround, enable automatic update. This will refresh the link
                                // the next time the workbook is opened in Excel.
                                ole.AutoUpdate = true;

                                Console.WriteLine($"Set AutoUpdate for linked OLE object (index {i}) on sheet \"{sheet.Name}\" from \"{sourcePath}\".");
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to set AutoUpdate for OLE object at index {i} on sheet \"{sheet.Name}\": {ex.Message}");
                            }
                        }
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook with refreshed OLE objects.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while refreshing linked OLE objects:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}