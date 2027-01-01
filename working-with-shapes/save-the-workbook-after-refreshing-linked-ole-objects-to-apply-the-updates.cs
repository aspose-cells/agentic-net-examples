using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RefreshLinkedOleObjects
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: \"{inputPath}\"");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

                // Refresh linked OLE objects by setting AutoUpdate = true.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];
                        if (ole.IsLink)
                        {
                            ole.AutoUpdate = true;
                            Console.WriteLine($"Set AutoUpdate=true for linked OLE object ID {i} on sheet \"{sheet.Name}\".");
                        }
                    }
                }

                // Save the workbook with the refreshed OLE data.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with refreshed OLE objects to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}