// Title: Insert a PNG image of an Excel worksheet into a Word document using Aspose.Cells and OpenXML SDK (C#)
// Common Searches: C# render first worksheet page to PNG with Aspose.Cells and embed into DOCX using OpenXML | how to programmatically add an Excel sheet image to a Word document in .NET | calculate EMU dimensions for OpenXML picture based on Excel page size | use reflection to create a WordprocessingDocument and insert a picture in C# | convert Excel worksheet to PNG and insert into DOCX with Aspose.Cells and OpenXML SDK
// Tags: Aspose.Cells worksheet to PNG rendering | OpenXML SDK insert picture into DOCX | C# EMU size calculation for OpenXML images | reflection based WordprocessingDocument creation | Excel to Word image conversion C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace InsertWorksheetImageIntoWord
{
    // The sample loads an Excel file with Aspose.Cells, renders the first worksheet page to a PNG, obtains its size in inches and converts it to EMUs, then creates a DOCX using the OpenXML SDK via reflection, adds the PNG as an image part, builds the required drawing elements with the calculated dimensions, inserts the picture into the document body, saves the Word file, and cleans up the temporary image.
    class Program
    {
        // Conversion constant: 1 inch = 914400 EMUs (English Metric Units)
        private const int EMU_PER_INCH = 914400;

        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string excelPath = "input.xlsx";
            string wordPath = "output.docx";
            string tempImagePath = "worksheet_page0.png";

            try
            {
                // -------------------------------------------------
                // 1. Render the first page of the first worksheet to PNG
                // -------------------------------------------------
                if (!File.Exists(excelPath))
                    throw new FileNotFoundException($"Excel file not found: {excelPath}");

                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0];

                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true // ensure a single image per sheet
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                // Render page 0 (first page) to a temporary PNG file
                renderer.ToImage(0, tempImagePath);

                // -------------------------------------------------
                // 2. Obtain image dimensions (in EMUs) without loading the image
                // -------------------------------------------------
                // Get page size in inches (returns float[2] => [width, height])
                float[] pageSizeInch = renderer.GetPageSizeInch(0);
                if (pageSizeInch == null || pageSizeInch.Length < 2)
                    throw new InvalidOperationException("Failed to retrieve page size.");

                long widthEmus = (long)(pageSizeInch[0] * EMU_PER_INCH);
                long heightEmus = (long)(pageSizeInch[1] * EMU_PER_INCH);

                // -------------------------------------------------
                // 3. Create a simple Word document (DOCX) and embed the image
                // -------------------------------------------------
                CreateWordDocumentWithImage(wordPath, tempImagePath, widthEmus, heightEmus);

                Console.WriteLine($"Word document created successfully: {wordPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary image file
                if (File.Exists(tempImagePath))
                {
                    try { File.Delete(tempImagePath); } catch { /* ignore cleanup errors */ }
                }
            }
        }

        private static void CreateWordDocumentWithImage(string docPath, string imagePath, long widthEmus, long heightEmus)
        {
            // Load the OpenXML types via reflection
            Type wordDocType = Type.GetType("DocumentFormat.OpenXml.Packaging.WordprocessingDocument, DocumentFormat.OpenXml")!;
            Type mainPartType = Type.GetType("DocumentFormat.OpenXml.Packaging.MainDocumentPart, DocumentFormat.OpenXml")!;
            Type documentType = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Document, DocumentFormat.OpenXml")!;
            Type bodyType = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Body, DocumentFormat.OpenXml")!;
            Type paragraphType = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Paragraph, DocumentFormat.OpenXml")!;
            Type runType = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Run, DocumentFormat.OpenXml")!;
            Type drawingType = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Drawing, DocumentFormat.OpenXml")!;
            Type imagePartType = Type.GetType("DocumentFormat.OpenXml.Packaging.ImagePart, DocumentFormat.OpenXml")!;
            Type imagePartEnum = Type.GetType("DocumentFormat.OpenXml.Packaging.ImagePartType, DocumentFormat.OpenXml")!;
            Type wordDocEnumType = Type.GetType("DocumentFormat.OpenXml.Packaging.WordprocessingDocumentType, DocumentFormat.OpenXml")!;

            // Create the WordprocessingDocument
            var createMethod = wordDocType.GetMethod("Create", new[] { typeof(string), wordDocEnumType })!;
            var docEnumValue = Enum.Parse(wordDocEnumType, "Document");
            object wordDoc = createMethod.Invoke(null, new object[] { docPath, docEnumValue })!;

            try
            {
                // Add main document part
                var addMainPartMethod = wordDocType.GetMethod("AddMainDocumentPart")!;
                object mainPart = addMainPartMethod.Invoke(wordDoc, null)!;

                // Initialize the document body
                object bodyInstance = Activator.CreateInstance(bodyType)!;
                object documentInstance = Activator.CreateInstance(documentType, new object[] { new object[] { bodyInstance } })!;
                var setDocumentProp = mainPartType.GetProperty("Document")!;
                setDocumentProp.SetValue(mainPart, documentInstance);

                // Add the image part
                var addImagePartMethod = mainPartType.GetMethod("AddImagePart", new[] { imagePartEnum })!;
                var pngEnum = Enum.Parse(imagePartEnum, "Png");
                object imagePart = addImagePartMethod.Invoke(mainPart, new object[] { pngEnum })!;

                // Feed image data
                using (FileStream imgStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                {
                    var feedDataMethod = imagePartType.GetMethod("FeedData")!;
                    feedDataMethod.Invoke(imagePart, new object[] { imgStream });
                }

                // Get relationship ID
                var getIdMethod = mainPartType.GetMethod("GetIdOfPart")!;
                string relationshipId = (string)getIdMethod.Invoke(mainPart, new[] { imagePart })!;

                // Build drawing element
                object drawingElement = CreatePictureElement(relationshipId, widthEmus, heightEmus);

                // Assemble run -> paragraph -> body
                object runInstance = Activator.CreateInstance(runType, new object[] { drawingElement })!;
                object paragraphInstance = Activator.CreateInstance(paragraphType, new object[] { runInstance })!;
                var bodyProp = documentType.GetProperty("Body")!;
                object bodyObj = bodyProp.GetValue(documentInstance)!;
                var appendMethod = bodyType.GetMethod("Append")!;
                appendMethod.Invoke(bodyObj, new[] { paragraphInstance });

                // Save the document
                var docProp = mainPartType.GetProperty("Document")!;
                object docObj = docProp.GetValue(mainPart)!;
                var saveMethod = docObj.GetType().GetMethod("Save")!;
                saveMethod.Invoke(docObj, null);
            }
            finally
            {
                // Dispose the WordprocessingDocument
                var disposeMethod = wordDocType.GetMethod("Dispose");
                disposeMethod?.Invoke(wordDoc, null);
            }
        }

        private static object CreatePictureElement(string relationshipId, long widthEmus, long heightEmus)
        {
            // Construct the required OpenXML objects via reflection
            Type drawingNs = Type.GetType("DocumentFormat.OpenXml.Wordprocessing.Drawing, DocumentFormat.OpenXml")!;
            Type inlineNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Inline, DocumentFormat.OpenXml")!;
            Type extentNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Extent, DocumentFormat.OpenXml")!;
            Type effectExtentNs = Type.GetType("DocumentFormat.OpenXml.Drawing.EffectExtent, DocumentFormat.OpenXml")!;
            Type docPropsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties, DocumentFormat.OpenXml")!;
            Type graphicNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Graphic, DocumentFormat.OpenXml")!;
            Type graphicDataNs = Type.GetType("DocumentFormat.OpenXml.Drawing.GraphicData, DocumentFormat.OpenXml")!;
            Type pictureNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.Picture, DocumentFormat.OpenXml")!;
            Type nonVisualPicPropsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureProperties, DocumentFormat.OpenXml")!;
            Type nonVisualDrawingPropsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.NonVisualDrawingProperties, DocumentFormat.OpenXml")!;
            Type nonVisualPicDrawingPropsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureDrawingProperties, DocumentFormat.OpenXml")!;
            Type pictureLocksNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.PictureLocks, DocumentFormat.OpenXml")!;
            Type blipNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Blip, DocumentFormat.OpenXml")!;
            Type blipFillNs = Type.GetType("DocumentFormat.OpenXml.Drawing.BlipFill, DocumentFormat.OpenXml")!;
            Type stretchNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Stretch, DocumentFormat.OpenXml")!;
            Type fillRectNs = Type.GetType("DocumentFormat.OpenXml.Drawing.FillRectangle, DocumentFormat.OpenXml")!;
            Type shapePropsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Pictures.ShapeProperties, DocumentFormat.OpenXml")!;
            Type transform2DNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Transform2D, DocumentFormat.OpenXml")!;
            Type offsetNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Offset, DocumentFormat.OpenXml")!;
            Type extentsNs = Type.GetType("DocumentFormat.OpenXml.Drawing.Extents, DocumentFormat.OpenXml")!;
            Type presetGeomNs = Type.GetType("DocumentFormat.OpenXml.Drawing.PresetGeometry, DocumentFormat.OpenXml")!;
            Type adjustValueListNs = Type.GetType("DocumentFormat.OpenXml.Drawing.AdjustValueList, DocumentFormat.OpenXml")!;
            Type shapeTypeValuesNs = Type.GetType("DocumentFormat.OpenXml.Drawing.ShapeTypeValues, DocumentFormat.OpenXml")!;

            // Extent (size of the picture)
            var extent = Activator.CreateInstance(extentNs, new object[] { widthEmus, heightEmus })!;
            // EffectExtent (no effect)
            var effectExtent = Activator.CreateInstance(effectExtentNs, new object[] { 0L, 0L, 0L, 0L })!;
            // Document properties for the picture
            var docProps = Activator.CreateInstance(docPropsNs, new object[] { 1U, "Picture 1" })!;

            // Non‑visual drawing properties
            var nonVisDrawProps = Activator.CreateInstance(nonVisualDrawingPropsNs, new object[] { 0U, "Picture 0" })!;
            var picLocks = Activator.CreateInstance(pictureLocksNs, new object[] { true })!;
            var nonVisPicDrawProps = Activator.CreateInstance(nonVisualPicDrawingPropsNs, new object[] { picLocks })!;
            var nonVisPicProps = Activator.CreateInstance(nonVisualPicPropsNs, new object[] { nonVisDrawProps, nonVisPicDrawProps, docProps })!;

            // Blip (image reference)
            var blip = Activator.CreateInstance(blipNs)!;
            blip.GetType().GetProperty("Embed")!.SetValue(blip, relationshipId);
            var fillRect = Activator.CreateInstance(fillRectNs)!;
            var stretch = Activator.CreateInstance(stretchNs, new object[] { fillRect })!;
            var blipFill = Activator.CreateInstance(blipFillNs, new object[] { blip, stretch })!;

            // Transform (position & size)
            var offset = Activator.CreateInstance(offsetNs, new object[] { 0L, 0L })!;
            var extents = Activator.CreateInstance(extentsNs, new object[] { widthEmus, heightEmus })!;
            var transform2D = Activator.CreateInstance(transform2DNs, new object[] { offset, extents })!;

            // Preset geometry (rectangle)
            var presetGeom = Activator.CreateInstance(presetGeomNs, new object[] { Activator.CreateInstance(adjustValueListNs) })!;
            presetGeom.GetType().GetProperty("Preset")!.SetValue(presetGeom, Enum.Parse(shapeTypeValuesNs, "Rectangle"));

            var shapeProps = Activator.CreateInstance(shapePropsNs, new object[] { transform2D, presetGeom })!;

            // Assemble picture
            var picture = Activator.CreateInstance(pictureNs, new object[] { nonVisPicProps, blipFill, shapeProps })!;
            var graphicData = Activator.CreateInstance(graphicDataNs, new object[] { picture })!;
            graphicData.GetType().GetProperty("Uri")!.SetValue(graphicData, "http://schemas.openxmlformats.org/drawingml/2006/picture");
            var graphic = Activator.CreateInstance(graphicNs, new object[] { graphicData })!;
            var inline = Activator.CreateInstance(inlineNs, new object[] { extent, effectExtent, docProps, graphic })!;

            // Set distances to zero
            foreach (string propName in new[] { "DistanceFromTop", "DistanceFromBottom", "DistanceFromLeft", "DistanceFromRight" })
            {
                var prop = inline.GetType().GetProperty(propName);
                if (prop != null)
                {
                    prop.SetValue(inline, Convert.ChangeType(0U, prop.PropertyType));
                }
            }

            // Wrap inline in a drawing element
            var drawing = Activator.CreateInstance(drawingNs, new object[] { inline })!;
            return drawing;
        }
    }
}
