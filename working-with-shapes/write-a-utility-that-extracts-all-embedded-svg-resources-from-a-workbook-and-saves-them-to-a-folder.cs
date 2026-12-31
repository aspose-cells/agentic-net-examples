using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SvgExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: SvgExtractor <inputWorkbookPath> <outputFolderPath>");
                    return;
                }

                string workbookPath = args[0];
                string outputFolder = args[1];

                // Verify input workbook exists
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                    return;
                }

                // Ensure output folder exists
                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                    Console.WriteLine($"Created output folder: {outputFolder}");
                }

                // Load the workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                    return;
                }

                Console.WriteLine($"Loaded workbook \"{workbookPath}\". Sheets count: {workbook.Worksheets.Count}");

                int totalSvgCount = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PictureCollection pictures = sheet.Pictures;
                    if (pictures == null || pictures.Count == 0)
                        continue;

                    for (int i = 0; i < pictures.Count; i++)
                    {
                        try
                        {
                            Picture pic = pictures[i];

                            // Retrieve raw image bytes (use Data property)
                            byte[] imgBytes = pic.Data;
                            if (imgBytes == null || imgBytes.Length == 0)
                                continue;

                            // Simple check for SVG content
                            string header = Encoding.UTF8.GetString(imgBytes, 0, Math.Min(100, imgBytes.Length));
                            if (!header.Contains("<svg"))
                                continue;

                            // Build a unique file name
                            string fileName = $"Sheet{sheet.Index + 1}_Pic{i + 1}.svg";
                            string fullPath = Path.Combine(outputFolder, fileName);

                            // Save the SVG bytes to file
                            File.WriteAllBytes(fullPath, imgBytes);

                            Console.WriteLine($"Extracted SVG: {fullPath}");
                            totalSvgCount++;
                        }
                        catch (Exception picEx)
                        {
                            Console.WriteLine($"Failed to process picture #{i + 1} on sheet \"{sheet.Name}\": {picEx.Message}");
                        }
                    }
                }

                Console.WriteLine($"Extraction complete. Total SVG images extracted: {totalSvgCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}