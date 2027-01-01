// Title: Generate HTML from an Excel workbook and embed image alt text based on cell addresses using Aspose.Cells for .NET
// Common Searches: how to add alt text to images exported by Aspose.Cells HTML save in C# | Aspose.Cells export pictures to HTML with alt attribute set to cell reference | move Aspose.Cells generated image files to a separate folder after HTML export | assign picture Name property from UpperLeftRow and UpperLeftColumn before saving as HTML | use regex in C# to insert or replace img alt attribute in Aspose.Cells generated HTML | convert zero‑based row and column indexes to Excel cell address in C#
// Tags: Aspose.Cells HTML export custom img alt attribute | set picture Name using UpperLeftRow UpperLeftColumn Aspose.Cells | relocate exported images to designated folder .NET | regex post‑process HTML to update img alt C# | row column index to Excel cell address conversion C#

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsHtmlExport
{
    // The sample loads an Excel workbook, names each picture with the address of its upper‑left cell, saves the workbook as HTML with images saved as separate files, moves those image files into a dedicated folder, and then rewrites the HTML using a regular expression to add or replace the alt attribute of each <img> tag with the corresponding cell address.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputHtml = "output.html";
            const string imagesFolder = "output_images";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                WorksheetCollection sheets = workbook.Worksheets;

                // Assign a unique name (cell address) to each picture
                foreach (Worksheet sheet in sheets)
                {
                    foreach (Picture pic in sheet.Pictures)
                    {
                        // Use UpperLeftRow / UpperLeftColumn properties to get the top‑left cell
                        int row = pic.UpperLeftRow;
                        int col = pic.UpperLeftColumn;

                        string cellAddress = GetCellAddress(row, col);
                        pic.Name = cellAddress; // This name will become part of the exported image file name
                    }
                }

                // Prepare HTML save options (images saved as separate files)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportImagesAsBase64 = false
                };

                // Ensure the image folder exists (clean previous run)
                if (Directory.Exists(imagesFolder))
                    Directory.Delete(imagesFolder, true);
                Directory.CreateDirectory(imagesFolder);

                // NOTE: In some Aspose.Cells versions ImageFolder/ImageFolderUri are not available.
                // Images will be saved next to the HTML file; we will move them later.
                // Save workbook as HTML
                workbook.Save(outputHtml, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML: {outputHtml}");

                // Move generated images to the designated folder
                MoveExportedImages(outputHtml, imagesFolder);

                // Post‑process HTML to add alt attributes based on image file names
                if (File.Exists(outputHtml))
                {
                    string htmlContent = File.ReadAllText(outputHtml);
                    string pattern = @"<img\s+([^>]*?)src\s*=\s*[""']([^""']+)[""']([^>]*?)>";
                    string replaced = Regex.Replace(htmlContent, pattern, match =>
                    {
                        string beforeSrc = match.Groups[1].Value;
                        string srcValue = match.Groups[2].Value;
                        string afterSrc = match.Groups[3].Value;

                        string fileName = Path.GetFileNameWithoutExtension(srcValue);
                        string altText = fileName; // e.g., "B2"

                        if (Regex.IsMatch(afterSrc, @"\balt\s*=", RegexOptions.IgnoreCase))
                        {
                            afterSrc = Regex.Replace(afterSrc,
                                @"\balt\s*=\s*[""'][^""']*[""']",
                                $"alt=\"{altText}\"",
                                RegexOptions.IgnoreCase);
                        }
                        else
                        {
                            afterSrc = $" alt=\"{altText}\"{afterSrc}";
                        }

                        return $"<img {beforeSrc}src=\"{srcValue}\"{afterSrc}>";
                    }, RegexOptions.IgnoreCase);

                    File.WriteAllText(outputHtml, replaced);
                    Console.WriteLine("Alt attributes added to all exported images.");
                }
                else
                {
                    Console.WriteLine($"Error: HTML file \"{outputHtml}\" was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Moves image files generated alongside the HTML to the specified images folder
        private static void MoveExportedImages(string htmlPath, string targetFolder)
        {
            try
            {
                string htmlDirectory = Path.GetDirectoryName(htmlPath) ?? "";
                string[] imageFiles = Directory.GetFiles(htmlDirectory, "*.png");

                foreach (string imgPath in imageFiles)
                {
                    string fileName = Path.GetFileName(imgPath);
                    string destPath = Path.Combine(targetFolder, fileName);
                    File.Move(imgPath, destPath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to move images - {ex.Message}");
            }
        }

        // Converts zero‑based row/column indexes to an Excel cell address (e.g., 0,0 => "A1")
        private static string GetCellAddress(int rowIndex, int columnIndex)
        {
            string columnLetter = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnLetter = Convert.ToChar('A' + modulo) + columnLetter;
                dividend = (dividend - modulo) / 26;
            }

            int rowNumber = rowIndex + 1;
            return $"{columnLetter}{rowNumber}";
        }
    }
}
