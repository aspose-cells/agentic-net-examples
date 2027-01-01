using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotCacheDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from a memory stream with cache parsing enabled
                using (MemoryStream inputStream = new MemoryStream(File.ReadAllBytes(inputPath)))
                {
                    // Create LoadOptions and enable parsing of pivot cached records
                    LoadOptions loadOptions = new LoadOptions
                    {
                        ParsingPivotCachedRecords = true
                    };

                    // Load the workbook using the stream and the load options
                    Workbook workbook = new Workbook(inputStream, loadOptions);

                    // Ensure there is at least one worksheet
                    if (workbook.Worksheets.Count == 0)
                    {
                        Console.WriteLine("The workbook does not contain any worksheets.");
                        return;
                    }

                    // Work with the first worksheet
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Ensure there is at least one pivot table
                    if (worksheet.PivotTables.Count == 0)
                    {
                        Console.WriteLine("No pivot tables found in the first worksheet.");
                        return;
                    }

                    // Get the first pivot table
                    PivotTable pivot = worksheet.PivotTables[0];

                    // ----- Modify the pivot table -----
                    // Example modification: change the pivot table name
                    string originalName = pivot.Name;
                    pivot.Name = "ModifiedPivot";

                    // Example modification: add a row field if possible
                    // (Assuming the source data has a column named "Category")
                    // This is defensive – if the field does not exist, the call is ignored.
                    try
                    {
                        // Add the first column (index 0) as a row field
                        pivot.AddFieldToArea(PivotFieldType.Row, 0);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Unable to add field to pivot: {ex.Message}");
                    }

                    // Refresh the pivot cache to ensure changes are applied
                    PivotCache cache = pivot.PivotCache;
                    if (cache != null)
                    {
                        cache.Refresh();
                    }

                    // Save the modified workbook back to a memory stream
                    using (MemoryStream outputStream = new MemoryStream())
                    {
                        workbook.Save(outputStream, SaveFormat.Xlsx);

                        // Ensure the output directory exists
                        string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                        if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                        {
                            Directory.CreateDirectory(outputDir);
                        }

                        // Write the stream to a physical file for verification
                        File.WriteAllBytes(outputPath, outputStream.ToArray());

                        Console.WriteLine($"Workbook loaded from stream, pivot \"{originalName}\" renamed to \"{pivot.Name}\", and saved to {outputPath}");
                    }

                    // Dispose the workbook explicitly (optional, as using statement would handle it)
                    workbook.Dispose();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}