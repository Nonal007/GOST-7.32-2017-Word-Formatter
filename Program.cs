using System;
using System.Linq;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace GostFormatter
{
    class Program
    {
        private const string FirstLineIndent = "709";        // 1,25 см
        private const string LineSpacingOneAndHalf = "360";  // 1,5 строки

        static void Main(string[] args)
        {
            Console.Write("Введите путь к файлу .docx: ");
            string filePath = Console.ReadLine();

            try
            {
                using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filePath, true))
                {
                    Body body = wordDoc.MainDocumentPart.Document.Body;

                    int pageCounter = 1;

                    foreach (var element in body.ChildElements)
                    {
                        // Пропуск первых двух страниц
                        if (pageCounter <= 2)
                        {
                            int pageBreaksCount =
                                element.Descendants<Break>().Count(b => b.Type == BreakValues.Page) +
                                element.Descendants<LastRenderedPageBreak>().Count();

                            if (pageBreaksCount > 0)
                            {
                                pageCounter += pageBreaksCount;
                            }

                            continue;
                        }

                        if (element is Table table)
                        {
                            FormatTable(table);
                            continue;
                        }

                        if (element is Paragraph paragraph)
                        {
                            ProcessParagraph(paragraph);
                        }
                    }

                    // Финальная прогонка только по интервалам:
                    // Перед = 0, После = 0, Авто = выключено.
                    FinalSpacingPass(body);

                    wordDoc.MainDocumentPart.Document.Save();

                    Console.WriteLine("Форматирование завершено.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Ошибка: {ex.Message}");
            }
        }

        static void ProcessParagraph(Paragraph p)
        {
            ParagraphProperties pPr = GetOrCreateParagraphProperties(p);

            string text = p.InnerText.Trim();

            bool isHeading = IsHeading(p);

            bool isTableCaption = text.StartsWith("Таблица", StringComparison.OrdinalIgnoreCase);

            bool isFigureCaption =
                text.StartsWith("Рисунок", StringComparison.OrdinalIgnoreCase) ||
                text.StartsWith("Рис.", StringComparison.OrdinalIgnoreCase);

            bool hasImage = p.Descendants<Drawing>().Any();

            SetParagraphSpacing(pPr);

            if (hasImage || isFigureCaption)
            {
                pPr.Justification = new Justification()
                {
                    Val = JustificationValues.Center
                };

                SetNoIndent(pPr);
                ApplyTextFormatting(p, isBold: false);
            }
            else if (isTableCaption)
            {
                pPr.Justification = new Justification()
                {
                    Val = JustificationValues.Left
                };

                SetNoIndent(pPr);
                ApplyTextFormatting(p, isBold: false);
            }
            else if (isHeading)
            {
                pPr.Justification = new Justification()
                {
                    Val = JustificationValues.Left
                };

                SetFirstLineIndent(pPr);
                RemoveTrailingDot(p);
                ApplyTextFormatting(p, isBold: true);
            }
            else
            {
                pPr.Justification = new Justification()
                {
                    Val = JustificationValues.Both
                };

                SetFirstLineIndent(pPr);
                ApplyTextFormatting(p, isBold: false);
            }
        }

        static void FormatTable(Table table)
        {
            TableProperties tblPr = table.TableProperties;

            if (tblPr == null)
            {
                tblPr = new TableProperties();
                table.PrependChild(tblPr);
            }

            tblPr.TableBorders = new TableBorders(
                new TopBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                },
                new BottomBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                },
                new LeftBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                },
                new RightBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                },
                new InsideHorizontalBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                },
                new InsideVerticalBorder
                {
                    Val = BorderValues.Single,
                    Size = 4,
                    Color = "000000"
                }
            );

            foreach (var cell in table.Descendants<TableCell>())
            {
                foreach (var para in cell.Elements<Paragraph>())
                {
                    ParagraphProperties pPr = GetOrCreateParagraphProperties(para);

                    SetParagraphSpacing(pPr);
                    SetNoIndent(pPr);

                    ApplyTextFormatting(para, isBold: false);
                }
            }
        }

        static void FinalSpacingPass(Body body)
        {
            int pageCounter = 1;

            foreach (var element in body.ChildElements)
            {
                // Пропускаем 1 и 2 страницу
                if (pageCounter <= 2)
                {
                    int pageBreaksCount =
                        element.Descendants<Break>().Count(b => b.Type == BreakValues.Page) +
                        element.Descendants<LastRenderedPageBreak>().Count();

                    if (pageBreaksCount > 0)
                    {
                        pageCounter += pageBreaksCount;
                    }

                    continue;
                }

                if (element is Paragraph paragraph)
                {
                    ForceBeforeAfterZero(paragraph);
                }

                if (element is Table table)
                {
                    foreach (var para in table.Descendants<Paragraph>())
                    {
                        ForceBeforeAfterZero(para);
                    }
                }
            }
        }

        static void ForceBeforeAfterZero(Paragraph p)
        {
            ParagraphProperties pPr = GetOrCreateParagraphProperties(p);

            SpacingBetweenLines spacing = pPr.SpacingBetweenLines;

            if (spacing == null)
            {
                spacing = new SpacingBetweenLines();
                pPr.SpacingBetweenLines = spacing;
            }

            // ВАЖНО:
            // Убираем интервалы в строках, если они были заданы стилем.
            spacing.BeforeLines = null;
            spacing.AfterLines = null;

            // ВАЖНО:
            // Именно это убирает значение "Авто" в Word.
            spacing.BeforeAutoSpacing = false;
            spacing.AfterAutoSpacing = false;

            // Ставим обычные интервалы "Перед" и "После" в 0.
            spacing.Before = "0";
            spacing.After = "0";
        }

        static ParagraphProperties GetOrCreateParagraphProperties(Paragraph p)
        {
            ParagraphProperties pPr = p.ParagraphProperties;

            if (pPr == null)
            {
                pPr = new ParagraphProperties();
                p.PrependChild(pPr);
            }

            return pPr;
        }

        static void SetParagraphSpacing(ParagraphProperties pPr)
        {
            pPr.SpacingBetweenLines = new SpacingBetweenLines()
            {
                Before = "0",
                After = "0",

                // ВАЖНО:
                // Отключает "Авто" перед и после абзаца.
                BeforeAutoSpacing = false,
                AfterAutoSpacing = false,

                // На случай, если в документе были интервалы в строках.
                BeforeLines = null,
                AfterLines = null,

                Line = LineSpacingOneAndHalf,
                LineRule = LineSpacingRuleValues.Auto
            };
        }

        static void SetFirstLineIndent(ParagraphProperties pPr)
        {
            pPr.Indentation = new Indentation()
            {
                FirstLine = FirstLineIndent,
                Left = "0",
                Right = "0"
            };
        }

        static void SetNoIndent(ParagraphProperties pPr)
        {
            pPr.Indentation = new Indentation()
            {
                FirstLine = "0",
                Left = "0",
                Right = "0"
            };
        }

        static void ApplyTextFormatting(Paragraph p, bool isBold)
        {
            foreach (var run in p.Descendants<Run>())
            {
                RunProperties rPr = run.RunProperties;

                if (rPr == null)
                {
                    rPr = new RunProperties();
                    run.PrependChild(rPr);
                }

                rPr.RunFonts = new RunFonts()
                {
                    Ascii = "Times New Roman",
                    HighAnsi = "Times New Roman",
                    ComplexScript = "Times New Roman"
                };

                rPr.FontSize = new FontSize()
                {
                    Val = "28"
                };

                rPr.FontSizeComplexScript = new FontSizeComplexScript()
                {
                    Val = "28"
                };

                rPr.Color = new Color()
                {
                    Val = "000000"
                };

                rPr.Italic = new Italic()
                {
                    Val = false
                };

                rPr.ItalicComplexScript = new ItalicComplexScript()
                {
                    Val = false
                };

                rPr.Bold = new Bold()
                {
                    Val = isBold
                };

                rPr.BoldComplexScript = new BoldComplexScript()
                {
                    Val = isBold
                };
            }
        }

        static bool IsHeading(Paragraph p)
        {
            ParagraphProperties pPr = p.ParagraphProperties;

            if (pPr?.ParagraphStyleId != null)
            {
                string styleId = pPr.ParagraphStyleId.Val?.Value ?? "";

                if (styleId.IndexOf("Heading", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    styleId.IndexOf("Заголовок", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }

            string text = p.InnerText.Trim();

            return Regex.IsMatch(text, @"^\d+(\.\d+)*\s+");
        }

        static void RemoveTrailingDot(Paragraph p)
        {
            var textNodes = p.Descendants<Text>().ToList();

            if (textNodes.Any())
            {
                var lastNode = textNodes.Last();
                lastNode.Text = lastNode.Text.TrimEnd().TrimEnd('.');
            }
        }
    }
}