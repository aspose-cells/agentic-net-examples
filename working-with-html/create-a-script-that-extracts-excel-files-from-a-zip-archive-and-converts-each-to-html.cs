// Title: C# program to extract Excel workbooks from a ZIP archive and convert each to HTML using Aspose.Cells
// Common Searches: C# extract .xlsx files from zip archive and save as HTML with Aspose.Cells | How to batch convert Excel files inside a zip to HTML using Aspose.Cells .NET | Aspose.Cells example for reading Excel entries from ZipArchive and exporting to HTML | Convert multiple Excel workbooks from a compressed archive to HTML in C# | Load workbook from ZipArchive entry stream and save as HTML using Aspose.Cells
// Tags: extract Excel files from zip archive C# | Aspose.Cells convert workbook to HTML | HtmlSaveOptions enable gridlines base64 images | batch process Excel formats in compressed archive | load workbook from ZipArchive entry stream

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

// The C# console application validates input arguments, opens a specified ZIP file, creates an output folder, and iterates through each entry. It filters for Excel extensions (.xls, .xlsx, .xlsm, .xlsb), loads each workbook directly from the entry stream with Aspose.Cells, and saves it as an HTML file using HtmlSaveOptions configured to export gridlines and embed images as Base64. The script logs successful conversions and handles errors for individual files or the archive gracefully.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program <zipFilePath> [outputDirectory]");
            return;
        }

        string zipFilePath = args[0];
        string outputDirectory = args.Length >= 2 ? args[1] : "ExtractedHtml";

        if (!File.Exists(zipFilePath))
        {
            Console.WriteLine($"Error: Zip file not found at '{zipFilePath}'.");
            return;
        }

        try
        {
            // Ensure the output directory exists
            Directory.CreateDirectory(outputDirectory);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating output directory '{outputDirectory}': {ex.Message}");
            return;
        }

        try
        {
            using (ZipArchive archive = ZipFile.OpenRead(zipFilePath))
            {
                int processedCount = 0;
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    // Process only files with Excel extensions
                    string extension = Path.GetExtension(entry.FullName).ToLowerInvariant();
                    if (extension != ".xls" && extension != ".xlsx" && extension != ".xlsm" && extension != ".xlsb")
                    {
                        continue;
                    }

                    Console.WriteLine($"Processing '{entry.FullName}'...");

                    try
                    {
                        // Load the workbook directly from the entry stream
                        using (Stream entryStream = entry.Open())
                        {
                            Workbook workbook = new Workbook(entryStream);

                            // Prepare HTML output path
                            string htmlFileName = Path.GetFileNameWithoutExtension(entry.Name) + ".html";
                            string htmlOutputPath = Path.Combine(outputDirectory, htmlFileName);

                            // Configure HTML save options (optional)
                            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                            {
                                ExportGridLines = true,
                                ExportImagesAsBase64 = true
                            };

                            // Save as HTML
                            workbook.Save(htmlOutputPath, htmlOptions);
                        }

                        Console.WriteLine($"Successfully saved HTML to '{Path.Combine(outputDirectory, Path.GetFileNameWithoutExtension(entry.Name) + ".html")}'.");
                        processedCount++;
                    }
                    catch (Exception fileEx)
                    {
                        Console.WriteLine($"Failed to convert '{entry.FullName}': {fileEx.Message}");
                    }
                }

                Console.WriteLine($"Processing completed. {processedCount} Excel file(s) converted to HTML.");
            }
        }
        catch (InvalidDataException zipEx)
        {
            Console.WriteLine($"The zip archive is invalid or corrupted: {zipEx.Message}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }
}
