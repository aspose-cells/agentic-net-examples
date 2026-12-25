using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExportCommentsToJson
{
    // DTO to hold comment information
    public class CellCommentInfo
    {
        public string SheetName { get; set; } = string.Empty;
        public string CellName { get; set; } = string.Empty;
        public string Author { get; set; } = string.Empty;
        public string Note { get; set; } = string.Empty;
        public bool IsVisible { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ExportCommentsToJson <input_excel_path> <output_json_path>");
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
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Collect all comments from all worksheets
                List<CellCommentInfo> allComments = new List<CellCommentInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    CommentCollection comments = sheet.Comments;

                    foreach (Comment comment in comments)
                    {
                        // Resolve cell address from row/column indices
                        string cellName = sheet.Cells[comment.Row, comment.Column].Name;

                        var info = new CellCommentInfo
                        {
                            SheetName = sheet.Name,
                            CellName = cellName,
                            Author = comment.Author ?? string.Empty,
                            Note = comment.Note ?? string.Empty,
                            IsVisible = comment.IsVisible
                        };

                        allComments.Add(info);
                    }
                }

                // Serialize to JSON with indentation
                var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(allComments, jsonOptions);

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write JSON to file
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully exported {allComments.Count} comment(s) to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}