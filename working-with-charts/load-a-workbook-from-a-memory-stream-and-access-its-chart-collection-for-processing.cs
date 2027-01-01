// Title: Load an Excel workbook from a MemoryStream and iterate its chart collection to update titles using Aspose.Cells for .NET
// Common Searches: c# load excel workbook from memory stream using aspose.cells | how to iterate charts in a workbook loaded from a stream with Aspose.Cells | change chart titles after reading workbook from MemoryStream in Aspose.Cells | example of processing chart collection after loading workbook from a stream in .NET | asp.net update chart properties after loading workbook from memory stream
// Tags: load workbook from MemoryStream with Aspose.Cells | iterate charts in worksheet Aspose.Cells | modify chart title programmatically Aspose.Cells | save workbook to XLSX file Aspose.Cells | process chart collection after stream load Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartDemo
{
    // The example creates a workbook with sample data and a column chart, saves it to a MemoryStream, loads a new Workbook from that stream, iterates each worksheet's chart collection, updates each chart's title, and saves the processed workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a sample workbook with some data and a chart
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                Cells cells = sourceSheet.Cells;

                // Populate sample data (A1:B5)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("A");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("B");
                cells["B3"].PutValue(20);
                cells["A4"].PutValue("C");
                cells["B4"].PutValue(30);
                cells["A5"].PutValue("D");
                cells["B5"].PutValue(40);

                // Add a column chart based on the data range
                int chartIndex = sourceSheet.Charts.Add(ChartType.Column, 7, 0, 20, 5);
                Chart chart = sourceSheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";
                chart.Title.Text = "Sample Column Chart";

                // ------------------------------------------------------------
                // Step 2: Save the workbook to a MemoryStream
                // ------------------------------------------------------------
                using (MemoryStream memoryStream = new MemoryStream())
                {
                    sourceWorkbook.Save(memoryStream, SaveFormat.Xlsx);
                    memoryStream.Position = 0; // Reset stream position for reading

                    // ------------------------------------------------------------
                    // Step 3: Load a new workbook from the MemoryStream
                    // ------------------------------------------------------------
                    Workbook loadedWorkbook = new Workbook(memoryStream);
                    Console.WriteLine("Workbook loaded from memory stream successfully.");

                    // ------------------------------------------------------------
                    // Step 4: Access and process the chart collection
                    // ------------------------------------------------------------
                    foreach (Worksheet ws in loadedWorkbook.Worksheets)
                    {
                        if (ws.Charts.Count == 0)
                        {
                            Console.WriteLine($"Worksheet \"{ws.Name}\" contains no charts.");
                            continue;
                        }

                        Console.WriteLine($"Worksheet \"{ws.Name}\" has {ws.Charts.Count} chart(s):");
                        for (int i = 0; i < ws.Charts.Count; i++)
                        {
                            try
                            {
                                Chart loadedChart = ws.Charts[i];
                                Console.WriteLine($"  Chart #{i + 1}");
                                Console.WriteLine($"    Type  : {loadedChart.Type}");
                                Console.WriteLine($"    Title : {loadedChart.Title?.Text ?? "(no title)"}");

                                // Example processing: change the chart title
                                if (loadedChart.Title != null)
                                {
                                    loadedChart.Title.Text = $"Processed Chart {i + 1}";
                                }
                            }
                            catch (Exception ex)
                            {
                                Console.Error.WriteLine($"    Error processing chart #{i + 1}: {ex.Message}");
                            }
                        }
                    }

                    // ------------------------------------------------------------
                    // Step 5: Save the processed workbook to a file for verification
                    // ------------------------------------------------------------
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "ProcessedWorkbook.xlsx");
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    loadedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Processed workbook saved to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
