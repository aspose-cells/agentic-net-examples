// Title: How to add a file:// hyperlink to an embedded OLE object icon in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add hyperlink to OLE object icon in Excel | embed file as OLE object and link to original file with Aspose.Cells | set Hyperlink.Address for OleObject in Aspose.Cells .NET | create Excel OLE object with icon and file:// link using Aspose.Cells | C# program to add OLE object with hyperlink to source document in XLSX
// Tags: OleObjects.Add with hyperlink Aspose.Cells | embed OLE object as icon C# | file URI hyperlink for Excel OLE shape | set Hyperlink.Address on OleObject | Aspose.Cells OLE object ProgID configuration | save workbook with OLE hyperlink .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddHyperlinkToOleObject
{
    // The example validates input paths, reads a source file and optional icon, creates a new workbook, adds an OLE object at a specific cell using Aspose.Cells, embeds the file data, configures the object to display as an icon with appropriate ProgID and file format, retrieves the read‑only Hyperlink object from the OLE shape, assigns a file:// URI pointing to the original file and a screen tip, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AddHyperlinkToOleObject <SourceFilePath> <OutputWorkbookPath>");
                return;
            }

            string sourceFilePath = args[0];
            string outputWorkbookPath = args[1];

            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"Error: Source file \"{sourceFilePath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputWorkbookPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory: {ex.Message}");
                return;
            }

            // Optional: an icon image to represent the OLE object in the sheet.
            string iconPath = Path.Combine(Path.GetDirectoryName(sourceFilePath) ?? string.Empty, "icon.png");
            byte[] iconBytes = File.Exists(iconPath) ? File.ReadAllBytes(iconPath) : new byte[0];

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Read the source file bytes (the data that will be embedded).
                byte[] sourceFileBytes = File.ReadAllBytes(sourceFilePath);

                // Add an OLE object to the worksheet.
                // Parameters: upper left row, upper left column, height (pixels), width (pixels), icon image bytes.
                int oleIndex = sheet.OleObjects.Add(2, 2, 100, 100, iconBytes);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Set the embedded object data.
                oleObject.ObjectData = sourceFileBytes;

                // Set basic OLE object properties.
                oleObject.DisplayAsIcon = true;                     // Show as an icon.
                oleObject.Label = Path.GetFileName(sourceFilePath); // Tooltip/label shown on hover.
                oleObject.ProgID = GetProgIdFromExtension(Path.GetExtension(sourceFilePath));
                oleObject.FileFormatType = GetFileFormatFromExtension(Path.GetExtension(sourceFilePath));
                oleObject.IsLink = false;                           // Embedded, not linked.

                // Add a hyperlink that points to the original source file.
                // Use the file:// URI scheme so Excel opens the file with the associated application.
                string fileUri = new Uri(Path.GetFullPath(sourceFilePath)).AbsoluteUri;

                // The Hyperlink property of OleObject (inherited from Shape) is read‑only.
                // Retrieve the Hyperlink object and set its properties.
                Hyperlink hyperlink = oleObject.Hyperlink;
                hyperlink.Address = fileUri;
                hyperlink.ScreenTip = $"Open original file: {Path.GetFileName(sourceFilePath)}";

                // Save the workbook.
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputWorkbookPath}\".");
                Console.WriteLine("OLE object with hyperlink added. Click the icon in Excel to open the source file.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        private static string GetProgIdFromExtension(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".doc":
                case ".docx":
                    return "Word.Document.12";
                case ".xls":
                case ".xlsx":
                    return "Excel.Sheet.12";
                case ".ppt":
                case ".pptx":
                    return "PowerPoint.Show.12";
                case ".pdf":
                    return "AcroExch.Document.DC";
                default:
                    // Generic OLE object.
                    return "Package";
            }
        }

        private static FileFormatType GetFileFormatFromExtension(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".doc":
                case ".docx":
                    return FileFormatType.Docx;
                case ".xls":
                case ".xlsx":
                    return FileFormatType.Xlsx;
                case ".ppt":
                case ".pptx":
                    return FileFormatType.Pptx;
                case ".pdf":
                    return FileFormatType.Pdf;
                default:
                    // Default to generic binary package.
                    return FileFormatType.Unknown;
            }
        }
    }
}
