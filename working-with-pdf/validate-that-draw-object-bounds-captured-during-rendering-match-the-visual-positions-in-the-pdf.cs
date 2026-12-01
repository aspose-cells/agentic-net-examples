// Title: How to verify that draw object bounds captured during Aspose.Cells PDF rendering match the visual positions in the output PDF (C#)
// Common Searches: C# Aspose.Cells record draw object coordinates with DrawObjectEventHandler and compare to expected cell layout | verify cell and shape positions after exporting a workbook to PDF using Aspose.Cells | calculate expected cell bounds from column width and row height for PDF rendering validation in Aspose.Cells | check that all drawn objects stay inside printable margins when saving a worksheet as PDF with Aspose.Cells | use tolerance‑based comparison to confirm PDF draw object bounds match worksheet layout in Aspose.Cells
// Tags: Aspose.Cells DrawObjectEventHandler PDF rendering | draw object bounds verification C# | cell position calculation Aspose.Cells PDF | shape coordinate validation Aspose.Cells export | page margin layout check Aspose.Cells PDF

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace DrawObjectBoundsValidation
{
    // Simple DTO to keep information about each drawn object
    // The example creates a workbook with defined column widths, row heights, and a rectangle shape, then saves it to PDF using PdfSaveOptions with a custom RecordingDrawObjectHandler that logs each DrawObject event (type, X, Y, width, height). After rendering, it retrieves page margins, converts column/row dimensions to points, computes the expected bounds for cell A1, and compares the recorded values against these expectations within a 0.5‑point tolerance. It also verifies that every recorded draw object lies inside the printable page area, reporting success only when all bounds match and no objects exceed the margins.
    public class DrawInfo
    {
        public DrawObjectEnum Type { get; set; }
        public string? CellName { get; set; }   // only for cell objects, nullable
        public float X { get; set; }
        public float Y { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
    }

    // Custom handler that records every draw call
    public class RecordingDrawObjectHandler : DrawObjectEventHandler
    {
        public List<DrawInfo> RecordedObjects { get; } = new List<DrawInfo>();

        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            var info = new DrawInfo
            {
                Type = drawObject.Type,
                X = x,
                Y = y,
                Width = width,
                Height = height,
                CellName = drawObject.Cell?.Name
            };
            RecordedObjects.Add(info);
        }
    }

    class Program
    {
        // Tolerance for floating point comparison (points)
        private const float Tolerance = 0.5f;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Build a workbook with a known layout
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Set explicit column widths (in characters) and row heights (in points)
                sheet.Cells.SetColumnWidth(0, 15); // Column A
                sheet.Cells.SetColumnWidth(1, 20); // Column B
                sheet.Cells.SetRowHeight(0, 30);   // Row 1
                sheet.Cells.SetRowHeight(1, 40);   // Row 2

                // Populate cells
                sheet.Cells["A1"].PutValue("TopLeft");
                sheet.Cells["B1"].PutValue("TopRight");
                sheet.Cells["A2"].PutValue("BottomLeft");
                sheet.Cells["B2"].PutValue("BottomRight");

                // Add a shape to have a non‑cell draw object
                Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 5, 0, 5, 0, 120, 60);
                shape.Text = "Sample Shape";

                // -----------------------------------------------------------------
                // 2. Prepare rendering options with a custom DrawObjectEventHandler
                // -----------------------------------------------------------------
                var drawHandler = new RecordingDrawObjectHandler();

                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    DrawObjectEventHandler = drawHandler
                };

                // -----------------------------------------------------------------
                // 3. Render workbook to PDF (this triggers the DrawObject events)
                // -----------------------------------------------------------------
                string pdfPath = "RenderedWorkbook.pdf";

                try
                {
                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Workbook saved to PDF: {pdfPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving PDF: {saveEx.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 4. Validate captured bounds
                // -----------------------------------------------------------------
                // Get page margins (points) from the worksheet's PageSetup
                PageSetup ps = sheet.PageSetup;
                float leftMargin = (float)ps.LeftMargin;   // points
                float topMargin = (float)ps.TopMargin;     // points
                float rightMargin = (float)ps.RightMargin; // points
                float bottomMargin = (float)ps.BottomMargin; // points

                // Compute expected position and size of cell A1 (row 0, column 0)
                // Convert column width and row height from pixels to points (1 pixel = 0.75 points)
                float col0Pixels = (float)sheet.Cells.GetColumnWidthPixel(0);
                float row0Pixels = (float)sheet.Cells.GetRowHeightPixel(0);
                float col0Points = col0Pixels * 0.75f;
                float row0Points = row0Pixels * 0.75f;

                float expectedA1X = leftMargin;
                float expectedA1Y = topMargin;

                // Find the recorded draw info for cell A1
                DrawInfo? a1Info = null;
                foreach (var info in drawHandler.RecordedObjects)
                {
                    if (info.Type == DrawObjectEnum.Cell && info.CellName == "A1")
                    {
                        a1Info = info;
                        break;
                    }
                }

                if (a1Info == null)
                {
                    Console.WriteLine("ERROR: No draw event captured for cell A1.");
                    return;
                }

                // Compare captured bounds with expected bounds (allowing tolerance)
                bool xMatch = Math.Abs(a1Info.X - expectedA1X) <= Tolerance;
                bool yMatch = Math.Abs(a1Info.Y - expectedA1Y) <= Tolerance;
                bool widthMatch = Math.Abs(a1Info.Width - col0Points) <= Tolerance;
                bool heightMatch = Math.Abs(a1Info.Height - row0Points) <= Tolerance;

                Console.WriteLine("Validation results for cell A1:");
                Console.WriteLine($"  Captured X = {a1Info.X:F2} pt, Expected X = {expectedA1X:F2} pt -> {(xMatch ? "OK" : "MISMATCH")}");
                Console.WriteLine($"  Captured Y = {a1Info.Y:F2} pt, Expected Y = {expectedA1Y:F2} pt -> {(yMatch ? "OK" : "MISMATCH")}");
                Console.WriteLine($"  Captured Width = {a1Info.Width:F2} pt, Expected Width = {col0Points:F2} pt -> {(widthMatch ? "OK" : "MISMATCH")}");
                Console.WriteLine($"  Captured Height = {a1Info.Height:F2} pt, Expected Height = {row0Points:F2} pt -> {(heightMatch ? "OK" : "MISMATCH")}");

                // Additional sanity check: all recorded objects must lie inside the printable area
                float printableWidth = (float)ps.PaperWidth - leftMargin - rightMargin;   // points
                float printableHeight = (float)ps.PaperHeight - topMargin - bottomMargin; // points

                bool allInside = true;
                foreach (var info in drawHandler.RecordedObjects)
                {
                    if (info.X < leftMargin - Tolerance ||
                        info.Y < topMargin - Tolerance ||
                        info.X + info.Width > leftMargin + printableWidth + Tolerance ||
                        info.Y + info.Height > topMargin + printableHeight + Tolerance)
                    {
                        allInside = false;
                        Console.WriteLine($"WARNING: Object {info.Type} (Cell={info.CellName}) out of printable bounds.");
                    }
                }

                Console.WriteLine(allInside
                    ? "All draw objects are within the printable page area."
                    : "Some draw objects exceed the printable page area.");

                // -----------------------------------------------------------------
                // 5. Summary
                // -----------------------------------------------------------------
                if (xMatch && yMatch && widthMatch && heightMatch && allInside)
                {
                    Console.WriteLine("SUCCESS: Draw object bounds match visual positions in the generated PDF.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Detected mismatches between captured bounds and expected positions.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }
    }
}
