using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class ArtifactRegressionRunner
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly HashSet<string> VisualPropertyNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "tblW", "tblLayout", "tblCellMar", "tblInd", "tblBorders",
            "trHeight", "cantSplit", "tcW", "tcMar", "vAlign", "textDirection",
            "jc", "spacing", "ind", "rFonts", "b", "bCs", "sz", "szCs", "position", "vertAlign",
            "pgSz", "pgMar", "cols", "docGrid"
        };
        private static readonly HashSet<string> RunPropertyNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "rFonts", "b", "bCs", "sz", "szCs", "position", "vertAlign"
        };

        public static int CompareSeatCards(string baselinePath, string candidatePath)
        {
            try
            {
                var baseline = LoadDocumentXml(baselinePath);
                var candidate = LoadDocumentXml(candidatePath);
                var baselineTables = baseline.Descendants(W + "tbl").ToList();
                var candidateTables = candidate.Descendants(W + "tbl").ToList();
                Require(baselineTables.Count > 0, "人工座位牌中没有表格。");
                Require(baselineTables.Count == candidateTables.Count,
                    "座位牌数量不同。人工：" + baselineTables.Count + "，生成：" + candidateTables.Count);

                for (var index = 0; index < baselineTables.Count; index++)
                {
                    var expectedCells = baselineTables[index].Descendants(W + "tc").ToList();
                    var actualCells = candidateTables[index].Descendants(W + "tc").ToList();
                    Require(expectedCells.Count == 4 && actualCells.Count == 4,
                        "第 " + (index + 1) + " 张座位牌不是四格布局。");

                    var expectedText = expectedCells.Select(GetText).ToArray();
                    var actualText = actualCells.Select(GetText).ToArray();
                    Require(expectedText.SequenceEqual(actualText, StringComparer.Ordinal),
                        "第 " + (index + 1) + " 张座位牌文字或双空格与人工成品不一致。");
                    Require(actualText[0] == actualText[3],
                        "第 " + (index + 1) + " 张座位牌只保留了一侧学号或左右学号不一致。");
                    if (!string.IsNullOrWhiteSpace(expectedText[0]))
                    {
                        Require(!string.IsNullOrWhiteSpace(actualText[0]),
                            "第 " + (index + 1) + " 张学员座位牌缺少左右学号。");
                    }
                    Require(!string.IsNullOrWhiteSpace(actualText[1]) && actualText[1] == actualText[2],
                        "第 " + (index + 1) + " 张座位牌左右姓名缺失或不一致。");

                    Require(VisualSignature(baselineTables[index]) == VisualSignature(candidateTables[index]),
                        "第 " + (index + 1) + " 张座位牌的字体、对齐或单元格格式与人工成品不一致。");
                }

                var baselineSections = baseline.Descendants(W + "sectPr").Select(VisualSignature).ToList();
                var candidateSections = candidate.Descendants(W + "sectPr").Select(VisualSignature).ToList();
                Require(baselineSections.Count > 0 && candidateSections.Count > 0 &&
                        baselineSections.All(item => item == baselineSections[0]) &&
                        candidateSections.All(item => item == baselineSections[0]),
                    "座位牌页面大小、页边距或分栏设置与人工成品不一致。");
                Require(ExplicitPageBreakCount(baseline) == ExplicitPageBreakCount(candidate),
                    "座位牌显式分页数量与人工成品不一致。");

                Console.WriteLine("PASS 座位牌结构回归 - " + candidateTables.Count + " 张；左右姓名、左右学号、字体、位置和页面设置一致");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAIL 座位牌结构回归 - " + ex.Message);
                return 1;
            }
        }

        public static int CompareRenderedPages(string baselineDirectory, string candidateDirectory, double threshold)
        {
            try
            {
                Require(threshold >= 0 && threshold <= 1, "视觉差异阈值必须在 0 到 1 之间。");
                var baselineFiles = GetPageFiles(baselineDirectory);
                var candidateFiles = GetPageFiles(candidateDirectory);
                Require(baselineFiles.Count > 0, "人工成品没有渲染页。");
                var commonPageCount = Math.Min(baselineFiles.Count, candidateFiles.Count);
                if (baselineFiles.Count != candidateFiles.Count)
                {
                    var extraPages = baselineFiles.Count > candidateFiles.Count
                        ? baselineFiles.Skip(commonPageCount)
                        : candidateFiles.Skip(commonPageCount);
                    Require(extraPages.All(IsBlankPage),
                        "PDF 页数不同且多出的末页含有可见内容。人工：" + baselineFiles.Count + "，生成：" + candidateFiles.Count);
                    Console.WriteLine("INFO ignored " + Math.Abs(baselineFiles.Count - candidateFiles.Count) +
                                      " verified blank trailing page(s)");
                }

                var pageDifferences = new List<double>();
                for (var index = 0; index < commonPageCount; index++)
                {
                    using (var baseline = new Bitmap(baselineFiles[index]))
                    using (var candidate = new Bitmap(candidateFiles[index]))
                    {
                        Require(baseline.Width == candidate.Width && baseline.Height == candidate.Height,
                            "第 " + (index + 1) + " 页渲染尺寸不同。");
                        var difference = MeanPixelDifference(baseline, candidate);
                        pageDifferences.Add(difference);
                        Console.WriteLine("PAGE " + (index + 1) + " difference=" + difference.ToString("0.000000", CultureInfo.InvariantCulture));
                    }
                }

                var maximum = pageDifferences.Max();
                var average = pageDifferences.Average();
                Require(maximum <= threshold,
                    "最大逐页差异 " + maximum.ToString("0.000000", CultureInfo.InvariantCulture) +
                    " 超过阈值 " + threshold.ToString("0.000000", CultureInfo.InvariantCulture));
                Console.WriteLine("PASS PDF 视觉回归 - " + commonPageCount + " content pages；平均差异=" +
                                  average.ToString("0.000000", CultureInfo.InvariantCulture) + "，最大差异=" +
                                  maximum.ToString("0.000000", CultureInfo.InvariantCulture));
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAIL PDF 视觉回归 - " + ex.Message);
                return 1;
            }
        }

        private static XDocument LoadDocumentXml(string path)
        {
            path = Path.GetFullPath(path);
            Require(File.Exists(path), "文件不存在：" + path);
            using (var archive = ZipFile.OpenRead(path))
            {
                var entry = archive.GetEntry("word/document.xml");
                Require(entry != null, "DOCX 缺少 word/document.xml：" + path);
                using (var stream = entry.Open()) return XDocument.Load(stream);
            }
        }

        private static string GetText(XElement cell)
        {
            return string.Concat(cell.Descendants(W + "t").Select(node => node.Value));
        }

        private static string VisualSignature(XElement element)
        {
            return string.Join("|", element.DescendantsAndSelf()
                .Where(node => VisualPropertyNames.Contains(node.Name.LocalName))
                .Where(node => !RunPropertyNames.Contains(node.Name.LocalName) || HasVisibleRunText(node))
                .Select(node => node.Name.LocalName + ":" + string.Join(",", node.Attributes()
                    .OrderBy(attribute => attribute.Name.LocalName, StringComparer.Ordinal)
                    .Select(attribute => attribute.Name.LocalName + "=" + attribute.Value)))
                .Distinct(StringComparer.Ordinal));
        }

        private static bool HasVisibleRunText(XElement property)
        {
            var run = property.Ancestors(W + "r").FirstOrDefault();
            return run == null || run.Descendants(W + "t").Any(text => !string.IsNullOrEmpty(text.Value));
        }

        private static int ExplicitPageBreakCount(XDocument document)
        {
            return document.Descendants(W + "br")
                .Count(node => string.Equals((string)node.Attribute(W + "type"), "page", StringComparison.OrdinalIgnoreCase));
        }

        private static List<string> GetPageFiles(string directory)
        {
            Require(Directory.Exists(directory), "渲染目录不存在：" + directory);
            return Directory.GetFiles(directory, "*.png")
                .OrderBy(GetPageNumber)
                .ThenBy(path => path, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static int GetPageNumber(string path)
        {
            var match = Regex.Match(Path.GetFileNameWithoutExtension(path), @"(\d+)$");
            return match.Success ? int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) : int.MaxValue;
        }

        private static double MeanPixelDifference(Bitmap baseline, Bitmap candidate)
        {
            const int maximumDimension = 320;
            var scale = Math.Min(1d, maximumDimension / (double)Math.Max(baseline.Width, baseline.Height));
            var width = Math.Max(1, (int)Math.Round(baseline.Width * scale));
            var height = Math.Max(1, (int)Math.Round(baseline.Height * scale));
            using (var left = new Bitmap(baseline, width, height))
            using (var right = new Bitmap(candidate, width, height))
            {
                double total = 0;
                for (var y = 0; y < height; y++)
                {
                    for (var x = 0; x < width; x++)
                    {
                        var a = left.GetPixel(x, y);
                        var b = right.GetPixel(x, y);
                        total += Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B);
                    }
                }
                return total / (width * height * 3d * 255d);
            }
        }

        private static bool IsBlankPage(string path)
        {
            using (var source = new Bitmap(path))
            {
                const int maximumDimension = 320;
                var scale = Math.Min(1d, maximumDimension / (double)Math.Max(source.Width, source.Height));
                var width = Math.Max(1, (int)Math.Round(source.Width * scale));
                var height = Math.Max(1, (int)Math.Round(source.Height * scale));
                using (var bitmap = new Bitmap(source, width, height))
                {
                    var nonWhitePixels = 0;
                    for (var y = 0; y < height; y++)
                    {
                        for (var x = 0; x < width; x++)
                        {
                            var color = bitmap.GetPixel(x, y);
                            if (color.R < 245 || color.G < 245 || color.B < 245) nonWhitePixels++;
                        }
                    }
                    return nonWhitePixels / (double)(width * height) <= 0.001;
                }
            }
        }

        private static void Require(bool condition, string message)
        {
            if (!condition) throw new InvalidDataException(message);
        }
    }
}
