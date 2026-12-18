// Title: How to save an Excel workbook with customized line sparklines to an XLSX file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add line sparklines and save workbook to a specific folder | Saving an Excel file with red sparkline markers and blue line color using Aspose.Cells | Aspose.Cells generate random data in B2:E11 and create sparklines for A2:A11 | Ensure output directory exists before calling Workbook.Save with Aspose.Cells C# | Set sparkline line weight and colors programmatically with Aspose.Cells .NET | Export a workbook containing sparklines to XLSX format using Aspose.Cells API
// Tags: Aspose.Cells create line sparkline group | Aspose.Cells export workbook to XLSX | Aspose.Cells customize sparkline marker color | Aspose.Cells customize sparkline series color | Aspose.Cells set sparkline line weight | Aspose.Cells populate cells with random numbers for sparklines | Aspose.Cells verify output folder before saving

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace SparklinesDemo
{
    // The C# program validates command‑line arguments, optionally loads an existing workbook, fills cells B2:E11 with random numbers, creates a line sparkline group covering A2:A11, sets red markers, blue series line, and a 0.75 line weight, ensures the output directory exists, and saves the workbook as an XLSX file using Aspose.Cells.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No output path specified.");
                    Console.WriteLine("Usage: SparklinesDemo.exe [inputWorkbookPath] outputWorkbookPath");
                    return;
                }

                string inputPath = null;
                string outputPath;

                if (args.Length == 1)
                {
                    // Only output path provided
                    outputPath = args[0];
                }
                else
                {
                    // Both input and output paths provided
                    inputPath = args[0];
                    outputPath = args[1];
                }

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load or create workbook
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Creating a new workbook...");
                    workbook = new Workbook();
                }

                // Work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for sparklines (columns B to E, rows 2..11)
                Random rnd = new Random();
                for (int row = 1; row <= 10; row++) // Row indices are zero‑based; row 1 = Excel row 2
                {
                    for (int col = 1; col <= 4; col++) // B=1, C=2, D=3, E=4
                    {
                        cells[row, col].PutValue(rnd.Next(10, 100));
                    }
                }

                // Define data and location ranges
                string dataRange = "B2:E11";

                // Location range for sparklines (A2:A11) expressed as CellArea
                CellArea location = new CellArea
                {
                    StartRow = 1,   // row 2 (zero‑based)
                    EndRow = 10,    // row 11
                    StartColumn = 0, // column A
                    EndColumn = 0
                };

                // Create the sparkline group
                int groupIndex = sheet.SparklineGroups.Add(SparklineType.Line, dataRange, false, location);
                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Customize sparkline appearance
                sparklineGroup.ShowMarkers = true;

                // Set marker color
                CellsColor markersColor = workbook.CreateCellsColor();
                markersColor.Color = Color.Red;
                sparklineGroup.MarkersColor = markersColor;

                // Set series (line) color
                CellsColor seriesColor = workbook.CreateCellsColor();
                seriesColor.Color = Color.Blue;
                sparklineGroup.SeriesColor = seriesColor;

                // Set line weight if supported
                sparklineGroup.LineWeight = 0.75;

                // Save the workbook
                Console.WriteLine($"Saving workbook with sparklines to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
