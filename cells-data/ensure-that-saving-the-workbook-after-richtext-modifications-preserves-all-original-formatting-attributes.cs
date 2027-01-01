// Title: Replace text in cells, shapes, and chart titles while preserving original rich‑text formatting and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells replace text in a cell without losing existing rich text formatting | preserve textbox shape rich text formatting after modifying its text with Aspose.Cells | keep chart title font styles when updating the title text in Aspose.Cells .NET | save workbook after rich‑text changes and retain all formatting using Aspose.Cells | use ReplaceOptions to maintain original font attributes when replacing text in Aspose.Cells C#
// Tags: Aspose.Cells ReplaceOptions font settings | cell rich text attribute preservation C# | shape textbox rich text update Aspose.Cells | chart title formatting retention Aspose.Cells | Workbook.Save Xlsx keep formatting

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;
using Aspose.Cells.Charts;

namespace RichTextPreserveDemo
{
    // The example loads or creates an Excel workbook, adds rich‑text to a cell, a textbox shape, and a chart title, then demonstrates how to replace text (e.g., "World" → "Aspose") using ReplaceOptions to copy the original font settings, updates shape text while re‑applying its previous style, and finally saves the workbook as XLSX, ensuring all original rich‑text formatting attributes are retained.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for input and output workbooks
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // -------------------------------------------------
                    // 1. Cell rich‑text example (A1 = "Hello World")
                    // -------------------------------------------------
                    Cell cell = ws.Cells["A1"];
                    cell.PutValue("Hello World");

                    // Apply formatting to "Hello"
                    FontSetting helloSetting = cell.Characters(0, 5);
                    helloSetting.Font.IsBold = true;
                    helloSetting.Font.Color = Color.Red;
                    helloSetting.Font.Size = 12;

                    // Apply formatting to "World"
                    FontSetting worldSetting = cell.Characters(6, 5);
                    worldSetting.Font.IsItalic = true;
                    worldSetting.Font.Color = Color.Blue;
                    worldSetting.Font.Size = 12;

                    // -------------------------------------------------
                    // 2. Shape (TextBox) rich‑text example
                    // -------------------------------------------------
                    Shape textBox = ws.Shapes.AddTextBox(0, 0, 100, 100, 300, 100);
                    FontSettingCollection shapeText = textBox.TextBody;

                    shapeText.Text = "Alpha Beta Gamma";

                    // Format "Alpha"
                    Style alphaStyle = workbook.CreateStyle();
                    alphaStyle.Font.Name = "Calibri";
                    alphaStyle.Font.Size = 14;
                    alphaStyle.Font.Color = Color.Green;
                    alphaStyle.Font.IsBold = true;
                    StyleFlag alphaFlag = new StyleFlag { FontName = true, FontSize = true, FontColor = true };
                    shapeText.Format(0, 5, alphaStyle.Font, alphaFlag);

                    // Format "Beta"
                    Style betaStyle = workbook.CreateStyle();
                    betaStyle.Font.Name = "Calibri";
                    betaStyle.Font.Size = 14;
                    betaStyle.Font.Color = Color.Purple;
                    betaStyle.Font.IsItalic = true;
                    StyleFlag betaFlag = new StyleFlag { FontName = true, FontSize = true, FontColor = true };
                    shapeText.Format(6, 4, betaStyle.Font, betaFlag);

                    // -------------------------------------------------
                    // 3. Chart title rich‑text example
                    // -------------------------------------------------
                    int chartIdx = ws.Charts.Add(ChartType.Column, 10, 0, 25, 10);
                    Chart chart = ws.Charts[chartIdx];
                    chart.Title.Text = "Sales Report Q1";
                    chart.Title.IsVisible = true;

                    // Apply formatting to "Sales"
                    FontSetting[] titleChars = chart.Title.Characters();
                    if (titleChars.Length >= 5)
                    {
                        titleChars[0].Font.IsBold = true;
                        titleChars[0].Font.Color = Color.DarkOrange;
                        titleChars[0].Font.Size = 16;
                    }
                }

                // -------------------------------------------------
                // MODIFY RICH‑TEXT WHILE PRESERVING ORIGINAL FORMATTING
                // -------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                Cell targetCell = worksheet.Cells["A1"];

                // Capture original formatting of "World"
                FontSetting originalWorldSetting = targetCell.Characters(6, 5);
                Font originalFont = originalWorldSetting.Font;

                // Prepare ReplaceOptions with captured formatting for the replacement text
                ReplaceOptions replaceOptions = new ReplaceOptions
                {
                    MatchEntireCellContents = false
                };

                FontSetting replaceFontSetting = new FontSetting(6, 6, workbook.Worksheets);
                replaceFontSetting.Font.IsBold = originalFont.IsBold;
                replaceFontSetting.Font.IsItalic = originalFont.IsItalic;
                replaceFontSetting.Font.Color = originalFont.Color;
                replaceFontSetting.Font.Size = originalFont.Size;
                replaceFontSetting.Font.Name = originalFont.Name;

                replaceOptions.FontSettings = new FontSetting[] { replaceFontSetting };

                // Perform the replacement ("World" -> "Aspose")
                workbook.Replace("World", "Aspose", replaceOptions);

                // -------------------------------------------------
                // MODIFY SHAPE TEXT (preserve formatting of unchanged parts)
                // -------------------------------------------------
                Shape shape = worksheet.Shapes[0]; // The first shape added (TextBox)
                FontSettingCollection shapeTextBody = shape.TextBody;

                // Find the start index of "Beta"
                int betaStart = shapeTextBody.Text.IndexOf("Beta", StringComparison.Ordinal);
                if (betaStart >= 0)
                {
                    // Delete the old text "Beta"
                    shapeTextBody.DeleteText(betaStart, 4);
                    // Insert new text "Delta"
                    shapeTextBody.InsertText(betaStart, "Delta");

                    // Apply the same formatting that "Beta" had (italic, purple, Calibri 14)
                    Style deltaStyle = workbook.CreateStyle();
                    deltaStyle.Font.Name = "Calibri";
                    deltaStyle.Font.Size = 14;
                    deltaStyle.Font.Color = Color.Purple;
                    deltaStyle.Font.IsItalic = true;

                    StyleFlag deltaFlag = new StyleFlag
                    {
                        FontName = true,
                        FontSize = true,
                        FontColor = true,
                        FontItalic = true
                    };

                    shapeTextBody.Format(betaStart, 5, deltaStyle.Font, deltaFlag);
                }

                // -------------------------------------------------
                // SAVE THE WORKBOOK
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
