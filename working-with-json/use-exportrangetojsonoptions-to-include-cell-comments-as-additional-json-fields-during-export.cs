using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace ExportRangeToJsonWithComments
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Alice");
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Bob");
                worksheet.Cells["C3"].PutValue(92);

                // -----------------------------------------------------------------
                // 3. Add comments to a few cells
                // -----------------------------------------------------------------
                // Comment on header cell B1
                Comment commentHeader = worksheet.Comments[worksheet.Comments.Add("B1")];
                commentHeader.Note = "This column contains employee names.";

                // Comment on data cell C2
                Comment commentScore = worksheet.Comments[worksheet.Comments.Add("C2")];
                commentScore.Note = "Score out of 100.";

                // -----------------------------------------------------------------
                // 4. Define the export range (including headers)
                // -----------------------------------------------------------------
                // Use fully qualified type to avoid ambiguity with System.Range
                Aspose.Cells.Range exportRange = worksheet.Cells.CreateRange("A1:C3");

                // -----------------------------------------------------------------
                // 5. Configure ExportRangeToJsonOptions
                //    - Include header row
                //    - Export empty cells as null (optional)
                //    - Export comments as additional JSON fields (if supported)
                // -----------------------------------------------------------------
                ExportRangeToJsonOptions jsonOptions = new ExportRangeToJsonOptions
                {
                    HasHeaderRow = true,
                    ExportEmptyCells = true,
                    ExportAsString = false,
                    Indent = "    " // 4‑space indentation for readability
                };

                // Attempt to enable comment export via reflection (property may not exist in all versions)
                var commentProp = typeof(ExportRangeToJsonOptions).GetProperty("ExportComments");
                if (commentProp != null && commentProp.CanWrite)
                {
                    commentProp.SetValue(jsonOptions, true);
                }
                else
                {
                    Console.WriteLine("Warning: ExportComments property not found on ExportRangeToJsonOptions. Comments will not be exported.");
                }

                // -----------------------------------------------------------------
                // 6. Export the range to JSON
                // -----------------------------------------------------------------
                string jsonResult = JsonUtility.ExportRangeToJson(exportRange, jsonOptions);

                // -----------------------------------------------------------------
                // 7. Output the JSON to console and file
                // -----------------------------------------------------------------
                Console.WriteLine("Exported JSON with comments:");
                Console.WriteLine(jsonResult);

                string outputPath = Path.Combine(Environment.CurrentDirectory, "ExportedDataWithComments.json");

                // Ensure the directory exists before writing
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                File.WriteAllText(outputPath, jsonResult);
                Console.WriteLine($"JSON saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}