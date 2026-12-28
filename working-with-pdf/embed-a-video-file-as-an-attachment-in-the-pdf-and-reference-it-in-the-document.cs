using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace EmbedVideoInPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the required files (place them in the same folder as the executable or provide full paths)
            const string videoFilePath = "sample_video.mp4";
            const string iconImagePath = "video_icon.png";
            const string outputPdfPath = "WorkbookWithVideo.pdf";

            // Verify that the video file exists
            if (!File.Exists(videoFilePath))
            {
                Console.WriteLine($"Error: Video file \"{videoFilePath}\" not found.");
                return;
            }

            // Verify that the icon image exists
            if (!File.Exists(iconImagePath))
            {
                Console.WriteLine($"Error: Icon image file \"{iconImagePath}\" not found.");
                return;
            }

            try
            {
                // Load video and icon bytes
                byte[] videoBytes = File.ReadAllBytes(videoFilePath);
                byte[] iconBytes = File.ReadAllBytes(iconImagePath);

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a descriptive text cell
                sheet.Cells["A1"].PutValue("Embedded Video Example");
                sheet.Cells["A2"].PutValue("Click the video icon below to open the attached video.");

                // Add the OLE object (video) to the worksheet.
                // The Add method requires the position (row, column) and size (height, width) in pixels,
                // plus the image data that will be shown as the icon.
                int oleIndex = sheet.OleObjects.Add(
                    topRow: 4,          // Row index (0‑based)
                    leftColumn: 1,      // Column index (0‑based)
                    height: 100,        // Height in pixels
                    width: 100,         // Width in pixels
                    imageData: iconBytes);

                // Retrieve the newly added OleObject
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Embed the video data into the OLE object.
                // Using the overload with six parameters to control icon update.
                oleObject.SetEmbeddedObject(
                    linkToFile: false,
                    objectData: videoBytes,
                    sourceFileName: Path.GetFileName(videoFilePath),
                    displayAsIcon: true,
                    label: "Sample Video",
                    updateIcon: false);

                // Optional OLE object properties to improve user experience
                oleObject.DisplayAsIcon = true;
                oleObject.Label = "Sample Video";
                oleObject.ProgID = "MediaPlayer.Media.1"; // ProgID for Windows Media Player
                oleObject.AutoLoad = true;
                oleObject.AutoUpdate = false;
                oleObject.ImageData = iconBytes;

                // Save the workbook as a PDF. The embedded OLE object becomes an attachment in the PDF.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: set PDF/A compliance (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to \"{outputPdfPath}\".");
                Console.WriteLine("The video file is embedded as an attachment and referenced by the icon in the document.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}