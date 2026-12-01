// Title: Insert cell‑address based alt attributes into images during HTML export of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add alt attribute with cell reference to exported HTML images | how to map an Excel picture to its top‑left cell and set alt text in HTML output using Aspose.Cells | Aspose.Cells generate accessible HTML with image alt tags showing cell addresses | example of adding alt text to images when saving a workbook as HTML in C# | Aspose.Cells HTML export include picture cell location in alt attribute
// Tags: Aspose.Cells HTML export with image alt attributes | map Excel picture to cell address C# | CellsHelper cell index to name example | accessible HTML output from workbook | add alt text to exported images Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Saving;
using Aspose.Cells.Drawing;

// The sample loads or creates an Excel workbook, optionally inserts a picture anchored to a specific cell, exports the workbook to HTML, builds a dictionary that maps each exported image file name to the picture's top‑left cell address using CellsHelper, injects an alt attribute containing that address into each <img> tag, and saves the accessible HTML file.
class Program
{
    static void Main()
    {
        try
        {
            // Paths for input workbook, image and output HTML
            const string excelPath = "input.xlsx";
            const string imagePath = "sample.png";
            const string htmlOutputPath = "output.html";

            // -----------------------------------------------------------------
            // 1. Load or create a workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            if (File.Exists(excelPath))
            {
                workbook = new Workbook(excelPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);
                cells["A4"].PutValue("Total:");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Insert an image if the sample image file exists
                if (File.Exists(imagePath))
                {
                    // Anchor picture to cell C2 (row index 1, column index 2)
                    int pictureIndex = sheet.Pictures.Add(1, 2, imagePath);
                    Picture pic = sheet.Pictures[pictureIndex];
                    pic.Width = 100;
                    pic.Height = 100;
                }
            }

            // -----------------------------------------------------------------
            // 2. Export the workbook to HTML (in-memory)
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExportImagesAsBase64 = false // keep images as separate files
            };

            string htmlContent;
            using (MemoryStream htmlStream = new MemoryStream())
            {
                workbook.Save(htmlStream, htmlOptions);
                htmlContent = Encoding.UTF8.GetString(htmlStream.ToArray());
            }

            // -----------------------------------------------------------------
            // 3. Build a map: image file name -> top‑left cell address (e.g., "C2")
            // -----------------------------------------------------------------
            Dictionary<string, string> imageToCellMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Worksheet activeSheet = workbook.Worksheets[workbook.Worksheets.ActiveSheetIndex];

            for (int i = 0; i < activeSheet.Pictures.Count; i++)
            {
                Picture picture = activeSheet.Pictures[i];
                string imageFileName = $"image{i}.png";

                // Convert picture's top‑left row/column to cell name
                string cellAddress = CellsHelper.CellIndexToName(picture.UpperLeftRow, picture.UpperLeftColumn);
                imageToCellMap[imageFileName] = cellAddress;
            }

            // -----------------------------------------------------------------
            // 4. Insert alt attributes into <img> tags
            // -----------------------------------------------------------------
            foreach (var kvp in imageToCellMap)
            {
                string srcPattern = $"src=\"{kvp.Key}\"";
                string replacement = $"src=\"{kvp.Key}\" alt=\"{kvp.Value}\"";
                htmlContent = htmlContent.Replace(srcPattern, replacement);
            }

            // -----------------------------------------------------------------
            // 5. Write the final HTML to disk
            // -----------------------------------------------------------------
            File.WriteAllText(htmlOutputPath, htmlContent, Encoding.UTF8);
            Console.WriteLine($"HTML file generated at: {Path.GetFullPath(htmlOutputPath)}");
            Console.WriteLine("Image alt attributes now contain the corresponding cell addresses.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
