using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace BatchCopyPictures
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                Console.WriteLine("Please provide a valid Excel workbook that contains pictures.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Ensure there is a summary worksheet; create if missing
                const string summarySheetName = "Summary";
                Worksheet summarySheet = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals(summarySheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        summarySheet = ws;
                        break;
                    }
                }

                if (summarySheet == null)
                {
                    int summaryIndex = workbook.Worksheets.Add();
                    summarySheet = workbook.Worksheets[summaryIndex];
                    summarySheet.Name = summarySheetName;
                    Console.WriteLine($"Created summary worksheet \"{summarySheetName}\".");
                }
                else
                {
                    // Clear existing pictures on the summary sheet
                    summarySheet.Pictures.Clear();
                    Console.WriteLine($"Existing pictures on \"{summarySheetName}\" cleared.");
                }

                // Variables to arrange pictures on the summary sheet
                int currentColumn = 0; // each picture will be placed in a new column
                int startRow = 0;      // start at the first row for every picture

                // Iterate through all worksheets except the summary sheet
                foreach (Worksheet sourceSheet in workbook.Worksheets)
                {
                    if (sourceSheet.Name.Equals(summarySheetName, StringComparison.OrdinalIgnoreCase))
                        continue; // skip the summary sheet itself

                    // Iterate through all shapes in the source worksheet
                    foreach (Shape shape in sourceSheet.Shapes)
                    {
                        // Identify picture shapes
                        if (shape is Picture sourcePic)
                        {
                            try
                            {
                                // Ensure picture data is available
                                if (sourcePic.Data == null || sourcePic.Data.Length == 0)
                                {
                                    Console.WriteLine($"Picture \"{sourcePic.Name}\" in sheet \"{sourceSheet.Name}\" has no data. Skipping.");
                                    continue;
                                }

                                // Add a copy of the picture to the summary sheet using a memory stream
                                using (MemoryStream ms = new MemoryStream(sourcePic.Data))
                                {
                                    int picIndex = summarySheet.Pictures.Add(startRow, currentColumn, ms);
                                    Picture newPic = summarySheet.Pictures[picIndex];

                                    // Preserve original size
                                    newPic.Height = sourcePic.Height;
                                    newPic.Width = sourcePic.Width;

                                    // Optionally preserve the original name for reference
                                    newPic.Name = $"{sourceSheet.Name}_{sourcePic.Name}";

                                    Console.WriteLine($"Copied picture \"{sourcePic.Name}\" from sheet \"{sourceSheet.Name}\" to summary sheet at column {currentColumn}.");
                                }

                                // Move to the next column for the next picture
                                currentColumn++;
                            }
                            catch (Exception picEx)
                            {
                                Console.WriteLine($"Failed to copy picture \"{sourcePic.Name}\" from sheet \"{sourceSheet.Name}\": {picEx.Message}");
                            }
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"All pictures have been copied to the summary sheet. Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}