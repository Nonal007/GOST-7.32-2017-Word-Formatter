using System;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace GostFormatter
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.Write("Введите абсолютный путь к файлу .docx: ");
            string filePath = Console.ReadLine();

            try
            {
                using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filePath, true))
                {
                    MainDocumentPart mainPart = wordDoc.MainDocumentPart;
                    Body body = mainPart.Document.Body;

                    // 1. Установка полей страницы по ГОСТ
                    var sectPrs = body.Elements<SectionProperties>();
                    foreach (var sectPr in sectPrs)
                    {
                        var pageMargin = sectPr.Elements<PageMargin>().FirstOrDefault();
                        if (pageMargin != null) pageMargin.Remove();

                        sectPr.Append(new PageMargin()
                        {
                            Left = 1701U,   // 30 мм
                            Right = 850U,   // 15 мм
                            Top = 1134,     // 20 мм
                            Bottom = 1134   // 20 мм
                        });
                    }

                    // 2. Форматирование абзацев
                    foreach (Paragraph paragraph in body.Elements<Paragraph>())
                    {
                        ParagraphProperties pPr = paragraph.ParagraphProperties;
                        if (pPr == null)
                        {
                            pPr = new ParagraphProperties();
                            paragraph.PrependChild(pPr);
                        }

                        // Проверка типа абзаца
                        bool isList = pPr.Elements<NumberingProperties>().Any();
                        ParagraphStyleId styleId = pPr.Elements<ParagraphStyleId>().FirstOrDefault();
                        bool isHeading = styleId != null && styleId.Val != null && styleId.Val.Value.StartsWith("Heading", StringComparison.OrdinalIgnoreCase);

                        // Установка полуторного интервала для всех элементов. 
                        // Явное обнуление интервалов до и после (Before/After) для устранения слипания.
                        var spacing = pPr.Elements<SpacingBetweenLines>().FirstOrDefault();
                        if (spacing != null) spacing.Remove();
                        pPr.Append(new SpacingBetweenLines() { Line = "360", LineRule = LineSpacingRuleValues.Auto, Before = "0", After = "0" });

                        // Форматирование применяется только к основному тексту
                        if (!isList && !isHeading)
                        {
                            var justification = pPr.Elements<Justification>().FirstOrDefault();
                            if (justification != null) justification.Remove();
                            pPr.Append(new Justification() { Val = JustificationValues.Both }); // По ширине

                            var indentation = pPr.Elements<Indentation>().FirstOrDefault();
                            if (indentation != null) indentation.Remove();
                            pPr.Append(new Indentation() { FirstLine = "709", Left = "0", Right = "0", Hanging = "0" }); // Отступ 1.25 см
                        }
                        else if (isList)
                        {
                            // Для списков возвращаем выравнивание по левому краю для предотвращения разрывов слов
                            var justification = pPr.Elements<Justification>().FirstOrDefault();
                            if (justification != null) justification.Remove();
                            pPr.Append(new Justification() { Val = JustificationValues.Left });
                        }

                        // 3. Форматирование текста (шрифт, размер, цвет)
                        foreach (Run run in paragraph.Elements<Run>())
                        {
                            RunProperties rPr = run.RunProperties;
                            if (rPr == null)
                            {
                                rPr = new RunProperties();
                                run.PrependChild(rPr);
                            }

                            // Шрифт Times New Roman
                            var runFonts = rPr.Elements<RunFonts>().FirstOrDefault();
                            if (runFonts != null) runFonts.Remove();
                            rPr.Append(new RunFonts() { Ascii = "Times New Roman", HighAnsi = "Times New Roman", ComplexScript = "Times New Roman" });

                            // Размер 14 пт
                            var fontSize = rPr.Elements<FontSize>().FirstOrDefault();
                            if (fontSize != null) fontSize.Remove();
                            rPr.Append(new FontSize() { Val = "28" });

                            var fontSizeCs = rPr.Elements<FontSizeComplexScript>().FirstOrDefault();
                            if (fontSizeCs != null) fontSizeCs.Remove();
                            rPr.Append(new FontSizeComplexScript() { Val = "28" });

                            // Черный цвет
                            var color = rPr.Elements<Color>().FirstOrDefault();
                            if (color != null) color.Remove();
                            rPr.Append(new Color() { Val = "000000" });
                        }
                    }

                    mainPart.Document.Save();
                    Console.WriteLine("Форматирование завершено.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Ошибка: {ex.Message}");
            }
        }
    }
}