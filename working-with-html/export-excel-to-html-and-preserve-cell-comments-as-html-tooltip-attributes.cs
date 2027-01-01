// Title: Convert an Excel workbook to HTML5 with cell comments rendered as tooltip title attributes using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to HTML5 preserving comments as tooltips in C# | How to include cell notes as title attributes when saving a workbook to HTML with Aspose.Cells | C# save workbook as HTML with embedded images and gridlines using Aspose.Cells | Generate HTML from .xlsx with comment tooltips using Aspose.Cells HtmlSaveOptions | Export Excel file to HTML5 with comments displayed on hover in .NET
// Tags: Aspose.Cells HtmlSaveOptions comment tooltip | export Excel to HTML5 with base64 images | preserve cell notes in HTML output Aspose | C# workbook to HTML with gridlines | Aspose.Cells generate HTML5 from .xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace ExportExcelToHtmlWithComments
{
    // The example loads an Excel workbook, optionally adds sample comments, configures HtmlSaveOptions to export gridlines, embed images as Base64, and target HTML5, then saves the workbook as an HTML file where each cell comment appears as a title attribute (tooltip) in the generated markup.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportExcelToHtmlWithComments <input.xlsx> <output.html>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // -----------------------------------------------------------------
                // 3. Add sample comments if the workbook has none (for demo purposes)
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                bool hasAnyComment = sheet.Comments.Count > 0;

                if (!hasAnyComment)
                {
                    Console.WriteLine("No comments found in the workbook. Adding sample comments for demonstration.");

                    // Add a comment to cell B2
                    sheet.Cells["B2"].PutValue("Revenue");
                    int commentIndex1 = sheet.Comments.Add("B2");
                    Comment comment1 = sheet.Comments[commentIndex1];
                    comment1.Author = "Author1";
                    comment1.Note = "Quarterly revenue figures";

                    // Add a comment to cell D5
                    sheet.Cells["D5"].PutValue(12345);
                    int commentIndex2 = sheet.Comments.Add("D5");
                    Comment comment2 = sheet.Comments[commentIndex2];
                    comment2.Author = "Author2";
                    comment2.Note = "Unique identifier for the employee.";
                }

                // -----------------------------------------------------------------
                // 4. Configure HTML save options
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,          // Keep grid lines
                    ExportImagesAsBase64 = true,     // Embed images
                    HtmlVersion = HtmlVersion.Html5 // Use HTML5
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook as HTML
                // -----------------------------------------------------------------
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML: \"{outputPath}\"");

                // -----------------------------------------------------------------
                // 6. Verify that comments appear as title attributes in the generated HTML.
                // -----------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    string htmlContent = File.ReadAllText(outputPath);
                    int titleCount = 0;
                    int index = 0;
                    while ((index = htmlContent.IndexOf("title=\"", index, StringComparison.OrdinalIgnoreCase)) != -1)
                    {
                        titleCount++;
                        index += 7; // Move past the found occurrence
                    }

                    Console.WriteLine($"Verification: Found {titleCount} title attribute(s) in the generated HTML (expected >= number of comments).");
                    if (titleCount == 0)
                    {
                        Console.WriteLine("Warning: No comment tooltips were detected. Check the HtmlSaveOptions configuration.");
                    }
                    else
                    {
                        Console.WriteLine("Comment tooltips are present in the HTML output.");
                    }
                }
                else
                {
                    Console.WriteLine($"Error: Expected HTML file \"{outputPath}\" was not created.");
                }
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 7. Global exception handling – report any unexpected failures.
                // -----------------------------------------------------------------
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
