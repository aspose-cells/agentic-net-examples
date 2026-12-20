// Title: Export all OLE objects from an Excel workbook to a formatted JSON file with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export OLE objects to JSON file | how to serialize OleObject collection from a workbook using Aspose.Cells | save Excel OLE object properties as JSON for auditing in .NET | extract OLE object metadata from each worksheet with Aspose.Cells | programmatically write OLE object details to JSON in C#
// Tags: Aspose.Cells export OLE objects to JSON | serialize OleObject collection .NET | extract OLE object metadata Excel | OleObjectInfo DTO serialization | write OLE properties to JSON file | audit Excel OLE objects programmatically | C# OleObject collection JSON export

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectsJsonExport
{
    // DTO that represents the data we want to audit for each OleObject
    // The example loads an Excel workbook with Aspose.Cells, iterates through every worksheet's OleObjects collection, captures each OleObject's properties into an OleObjectInfo DTO, aggregates the DTOs into a list, and then serializes the list to an indented JSON file at a user‑specified location, including argument validation, file existence checks, and output directory creation.
    public class OleObjectInfo
    {
        public string WorksheetName { get; set; }
        public int Index { get; set; }
        public string Name { get; set; }
        public string ProgID { get; set; }
        public string ObjectSourceFullName { get; set; }
        public string ImageSourceFullName { get; set; }
        public bool DisplayAsIcon { get; set; }
        public bool AutoLoad { get; set; }
        public bool AutoUpdate { get; set; }
        public string Label { get; set; }
        public string Title { get; set; }
        public string AlternativeText { get; set; }
        public double UpperLeftRow { get; set; }
        public double UpperLeftColumn { get; set; }
        public double LowerRightRow { get; set; }
        public double LowerRightColumn { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public int ZOrderPosition { get; set; }
        public bool IsLink { get; set; }
        public bool IsAutoSize { get; set; }
        public bool IsHidden { get; set; }
        public bool IsLockAspectRatio { get; set; }
        public double RotationAngle { get; set; }
        public bool IsPrintable { get; set; }
        public string FileFormatType { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output JSON path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: OleObjectsJsonExport <inputWorkbookPath> <outputJsonPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                List<OleObjectInfo> oleInfos = new List<OleObjectInfo>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleCollection = sheet.OleObjects;

                    // Iterate through each OleObject in the collection
                    for (int i = 0; i < oleCollection.Count; i++)
                    {
                        OleObject ole = oleCollection[i];

                        OleObjectInfo info = new OleObjectInfo
                        {
                            WorksheetName = sheet.Name,
                            Index = i,
                            Name = ole.Name,
                            ProgID = ole.ProgID,
                            ObjectSourceFullName = ole.ObjectSourceFullName,
                            ImageSourceFullName = ole.ImageSourceFullName,
                            DisplayAsIcon = ole.DisplayAsIcon,
                            AutoLoad = ole.AutoLoad,
                            AutoUpdate = ole.AutoUpdate,
                            Label = ole.Label,
                            Title = ole.Title,
                            AlternativeText = ole.AlternativeText,
                            UpperLeftRow = ole.UpperLeftRow,
                            UpperLeftColumn = ole.UpperLeftColumn,
                            LowerRightRow = ole.LowerRightRow,
                            LowerRightColumn = ole.LowerRightColumn,
                            Width = ole.Width,
                            Height = ole.Height,
                            ZOrderPosition = ole.ZOrderPosition,
                            IsLink = ole.IsLink,
                            IsAutoSize = ole.IsAutoSize,
                            IsHidden = ole.IsHidden,
                            IsLockAspectRatio = ole.IsLockAspectRatio,
                            RotationAngle = ole.RotationAngle,
                            IsPrintable = ole.IsPrintable,
                            FileFormatType = ole.FileFormatType.ToString()
                        };

                        oleInfos.Add(info);
                    }
                }

                // Serialize the list to JSON with indentation for readability
                JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };

                string json = JsonSerializer.Serialize(oleInfos, jsonOptions);

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully exported {oleInfos.Count} OleObject(s) to JSON file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
