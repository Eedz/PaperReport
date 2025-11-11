using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using ITCProductsDataAccess;
using ITCTypeLib;
using OpenXMLHelper;
using System.ComponentModel.DataAnnotations.Schema;
using System.Linq;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace PaperReport
{
    internal class Program
    {

        enum ReportType {             NonP01InProgress,
            Projects2to4InProgress,
            P01InProgress,
            P01Published
        }

        enum PaperGroup
        {
            FourC,
            Korea,
            Japan,
            P01,
            NewZealand,
            CrossCountry,
            Unknown
        }

#if !DEBUG 
        static string repoPath = "\\\\psychfile\\psych$\\psych-lab-gfong\\ITC Database\\Automated Reports\\";
#else
        static string repoPath = "\\\\psychfile\\psych$\\psych-lab-gfong\\ITC Database\\Dev\\Reports\\";
#endif 
        static List<ITCPublishedPaper> publishedPapers;
        static List<ITCPaper> unpublishedPapers;


        static NumberingDefinitionsPart numberingPart;
        static int numberingId = 50;



        static void Main(string[] args)
        {
            publishedPapers = DataAccess.ListAllPublishedPapers();
            unpublishedPapers = DataAccess.ListAllUnpublishedPapers();
            unpublishedPapers = unpublishedPapers.Where(x=>x.Status.ID == 2 || x.Status.ID == 4 || x.Status.ID == 5).ToList();
            try
            {
                CreateNonP01InProgress();
                CreateProjects2to4InProgress();
                CreateP01InProgress();
                CreateP01Published();
            }
            catch (Exception e)
            {
                Console.WriteLine(e.Message);
            }
        }

        // DONE
        static void CreateNonP01InProgress()
        {
            string filepath = repoPath + $"In-Progress Papers (Non P01) ({DateTime.Now.ToString("dd-MMM-yyyy")}).docx";

            // gather data
            var papers = GetData(ReportType.NonP01InProgress);

            WordprocessingDocument doc = CreateDocument(filepath);
            Body body = doc.MainDocumentPart.Document.Body;
            if (body == null)
                throw new Exception("Document body is null");

            Console.WriteLine("Creating In-Progress Papers (Non P01) report...");

            using (doc)
            {
                // apply footer
                XMLUtilities.ApplyFooter(doc, "Generated on " + DateTime.Today.ToString("ddMMMyyyy"));

                ParagraphBorders paragraphBorders1 = new ParagraphBorders();
                TopBorder topBorder1 = new TopBorder() { Val = BorderValues.Single, Color = "auto", Size = (UInt32Value)4U, Space = (UInt32Value)0U };
                paragraphBorders1.Append(topBorder1);

                doc.MainDocumentPart.FooterParts.FirstOrDefault().Footer.Descendants<ParagraphProperties>().FirstOrDefault().Append(paragraphBorders1);

                

                // title
                Paragraph p1  = XMLUtilities.NewParagraph("Non-P01 Paper List", JustificationValues.Center, "28", "Arial");
                p1.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p1);
                Paragraph p2 = XMLUtilities.NewParagraph("Date: " + DateTime.Today.ToString("MMM d, yyyy"), JustificationValues.Center, "28", "Arial");
                p2.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p2);
                Paragraph p3 = XMLUtilities.NewParagraph("Total = " + papers.Count(), JustificationValues.Center, "28", "Arial");
                p3.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p3);


                Paragraph datasets = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new ParagraphBorders(new BottomBorder() { Val=BorderValues.Single, Color="000000", Size = 6, Space=1 }));
                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial" });
                rPr.Append(new FontSize() { Val = "21" });
                Run run = new Run(rPr);
                run.Append(new Text("Datasets: Everything except P01") { Space = SpaceProcessingModeValues.Preserve });
                datasets.Append(pPr, run);
                body.Append(datasets);


                // create TOC
                Paragraph tocheading = new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId() { Val = "Heading1" }),
                    new Run(new Text("Table of Contents"))
                );

                body.Append(tocheading, TOCHeading1());

                // list publications etc.
                var inprogress = papers.Where(x => x.Status.ID == 2);
                string heading = $"In-Progress = {inprogress.Count()}";
                ListPapersTitleAuthor(body, inprogress, heading);

                var submitted = papers.Where(x=>x.Status.ID==4);
                heading = $"Submitted = {submitted.Count()}";
                ListPapersTitleAuthor(body, submitted, heading);

                var inpress = papers.Where(x => x.Status.ID == 5);
                heading = $"In-Press = {inpress.Count()}";
                ListPapersTitleAuthor(body, inpress, heading);

                foreach (Text t in body.Descendants<Text>())
                {
                    t.Text = XMLUtilities.ReplaceHexadecimalSymbols(t.Text);
                }
            }

            OutputReport(filepath);
        }

        // DONE
        static void CreateProjects2to4InProgress()
        {
            string filepath = repoPath + $"In-Progress Papers (P01 Projects 2-4 & Cores) ({ DateTime.Now.ToString("dd-MMM-yyyy")}).docx";

            // gather data
            var papers = GetData(ReportType.Projects2to4InProgress);

            WordprocessingDocument doc = CreateDocument(filepath);
            Body body = doc.MainDocumentPart.Document.Body;
            if (body == null)
                throw new Exception("Document body is null");

            Console.WriteLine("Creating In-Progress Papers (P01 Projects 2-4 & Cores) report...");

            using (doc)
            {
                // apply footer
                XMLUtilities.ApplyFooter(doc, "Generated on " + DateTime.Today.ToString("ddMMMyyyy"));

                ParagraphBorders paragraphBorders1 = new ParagraphBorders();
                TopBorder topBorder1 = new TopBorder() { Val = BorderValues.Single, Color = "auto", Size = (UInt32Value)4U, Space = (UInt32Value)0U };
                paragraphBorders1.Append(topBorder1);
                doc.MainDocumentPart.FooterParts.FirstOrDefault().Footer.Descendants<ParagraphProperties>().FirstOrDefault().Append(paragraphBorders1);


                // title
                Paragraph p1 = XMLUtilities.NewParagraph("P01 Projects 2-4 & Cores Paper List", JustificationValues.Center, "28", "Arial");
                p1.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p1);
                Paragraph p2 = XMLUtilities.NewParagraph("Date: " + DateTime.Today.ToString("MMM d, yyyy"), JustificationValues.Center, "28", "Arial");
                p2.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p2);
                Paragraph p3 = XMLUtilities.NewParagraph("Total = " + papers.Count(), JustificationValues.Center, "28", "Arial");
                p3.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p3);

                Paragraph datasets = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new ParagraphBorders(new BottomBorder() { Val = BorderValues.Single, Color = "000000", Size = 6, Space = 1 }));
                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial" });
                rPr.Append(new FontSize() { Val = "21" });
                Run run = new Run(rPr);
                run.Append(new Text("Datasets: P01-P2-Products, P01-P3-Youth, P01-P4-ETM, P01-P5-Modelling, P01-Pilot Study, P01-X-Country") { Space = SpaceProcessingModeValues.Preserve });
                datasets.Append(pPr, run);
                body.Append(datasets);

                // create TOC
                Paragraph tocheading = new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId() { Val = "Heading1" }),
                    new Run(new Text("Table of Contents"))
                );

                body.Append(tocheading, TOCHeading1());

                // list publications
                var inprogress = papers.Where(x => x.Status.ID == 2);
                string heading = $"In-Progress = {inprogress.Count()}";
                ListPapersTitleAuthor(body, inprogress, heading);

                var submitted = papers.Where(x => x.Status.ID == 4);
                heading = $"Submitted = {submitted.Count()}";
                ListPapersTitleAuthor(body, submitted, heading);

                var inpress = papers.Where(x => x.Status.ID == 5);
                heading = $"In-Press = {inpress.Count()}";
                ListPapersTitleAuthor(body, inpress, heading);
                // fix some invalid characters
                foreach (Text t in body.Descendants<Text>())
                {
                    t.Text = XMLUtilities.ReplaceHexadecimalSymbols(t.Text);
                }
            }

            OutputReport(filepath);
        }

        // DONE
        static void CreateP01InProgress()
        {
            string filepath = repoPath + $"In-Progress Papers (P01 Project 1) ({DateTime.Now.ToString("dd-MMM-yyyy")}).docx";

            // gather data
            var papers =  GetData(ReportType.P01InProgress);

            WordprocessingDocument doc = CreateDocument(filepath);
            Body body = doc.MainDocumentPart.Document.Body;
            if (body == null)
                throw new Exception("Document body is null");

            Console.WriteLine("Creating In-Progress Papers (Project 1) report...");

            using (doc)
            {
                // apply footer
                XMLUtilities.ApplyFooter(doc, "Generated on " + DateTime.Today.ToString("ddMMMyyyy"));

                ParagraphBorders paragraphBorders1 = new ParagraphBorders();
                TopBorder topBorder1 = new TopBorder() { Val = BorderValues.Single, Color = "auto", Size = (UInt32Value)4U, Space = (UInt32Value)0U };
                paragraphBorders1.Append(topBorder1);

                doc.MainDocumentPart.FooterParts.FirstOrDefault().Footer.Descendants<ParagraphProperties>().FirstOrDefault().Append(paragraphBorders1);



                // title
                Paragraph p1 = XMLUtilities.NewParagraph("P01 Project 1 In-Progress Paper List", JustificationValues.Center, "28", "Arial");
                p1.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p1);
                Paragraph p2 = XMLUtilities.NewParagraph("Date: " + DateTime.Today.ToString("MMM d, yyyy"), JustificationValues.Center, "28", "Arial");
                p2.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p2);
                Paragraph p3 = XMLUtilities.NewParagraph("Total = " + papers.Count(), JustificationValues.Center, "28", "Arial");
                p3.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p3);


                Paragraph datasets = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new ParagraphBorders(new BottomBorder() { Val = BorderValues.Single, Color = "000000", Size = 6, Space = 1 }));
                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial" });
                rPr.Append(new FontSize() { Val = "21" });
                Run run = new Run(rPr);
                run.Append(new Text("Datasets: 4CV1-5, NZL1-6, KRA1-5, JP1-4") { Space = SpaceProcessingModeValues.Preserve });
                datasets.Append(pPr, run);
                body.Append(datasets);


                // create TOC


                //MakeToCXML(body);
                Paragraph tocParagraph =
                    new Paragraph(
                        new Run(
                            // This is the TOC field code
                            new FieldChar() { FieldCharType = FieldCharValues.Begin },
                            new FieldCode(" TOC \\o \"1-3\" \\h \\z \\u ") { Space = SpaceProcessingModeValues.Preserve },
                            new FieldChar() { FieldCharType = FieldCharValues.Separate },
                            new Text("Table of Contents will be generated here"),
                            new FieldChar() { FieldCharType = FieldCharValues.End }
                        )
                    );

                // Optional: Add a heading "Table of Contents"
                Paragraph tocheading = new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId() { Val = "Heading1" }),
                    new Run(new Text("Table of Contents"))
                );

                body.Append(tocheading, tocParagraph);

 

                var inprogress = papers.Where(x => x.Status.ID == 2);
                var submitted = papers.Where(x => x.Status.ID == 4);
                var inpress = papers.Where(x => x.Status.ID == 5);

                body.Append(XMLUtilities.Heading1Para($"Total = {papers.Count}"));
                body.Append(XMLUtilities.Heading1Para($"In-Progress = {inprogress.Count()}"));
                body.Append(XMLUtilities.Heading1Para($"Submitted = {submitted.Count()}"));
                body.Append(XMLUtilities.Heading1Para($"In-Press = {inpress.Count()}"));
                // list publications etc.
                
                // 4CV
                //var fourcv = papers.Where(x=>x.DataUsed.Any(y => y.DataUsed.StartsWith("4CV") && !IsCrossCountry(x))).ToList();
                var paperDictionary = GroupByCountryGroup(papers);
                //CreateCountrySection(body, fourcv, "4CV");
                CreateCountrySection(body, paperDictionary[PaperGroup.FourC], "4CV");
                // JP
                //var jp = papers.Where(x => x.DataUsed.Any(y => y.DataUsed.StartsWith("JP") && !IsCrossCountry(x))).ToList();
                //CreateCountrySection(body, jp, "JP");
                CreateCountrySection(body, paperDictionary[PaperGroup.Japan], "JP");
                // KRA
               // var kra = papers.Where(x => x.DataUsed.Any(y => y.DataUsed.StartsWith("KRA") && !IsCrossCountry(x))).ToList();
                //CreateCountrySection(body, kra, "KRA");
                CreateCountrySection(body, paperDictionary[PaperGroup.Korea], "KRA");

                // NZL
               // var nzl = papers.Where(x => x.DataUsed.Any(y => y.DataUsed.StartsWith("NZL") && !IsCrossCountry(x))).ToList();
                //CreateCountrySection(body, nzl, "NZL");
                CreateCountrySection(body, paperDictionary[PaperGroup.NewZealand], "NZL");


                

                // Cross country
                var xcountry = papers.Where(x => IsCrossCountry(x)).ToList();
                //CreateCountrySection(body, xcountry, "Cross country");
                CreateCountrySection(body, paperDictionary[PaperGroup.CrossCountry], "Cross country");


                foreach (Text t in body.Descendants<Text>())
                {
                    t.Text = XMLUtilities.ReplaceHexadecimalSymbols(t.Text);
                }
            }

            //create an instance of Word
            Word.Application appWord = new Word.Application
            {
                Visible = false
            };

            // open the document
            Word.Document docReport = appWord.Documents.Open(filepath);

            // update TOC
            docReport.TablesOfContents[1].Update();
            Word.Section sec = docReport.Sections[1];
            // add page numbers
            sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers.Add(Word.WdPageNumberAlignment.wdAlignPageNumberRight, true);

            // format tags
            ReportFormatting formatting = new ReportFormatting();
            formatting.FormatTags(appWord, docReport, false);
            docReport.Save();
            // show the document
            appWord.Visible = true;
        }

        static void CreateP01Published()
        {
            string filepath = repoPath + $"Published Papers (P01 Projects & Cores) ({DateTime.Now.ToString("dd-MMM-yyyy")}).docx";

            // gather data
            var papers = GetData(ReportType.P01Published);

            WordprocessingDocument doc = CreateDocument(filepath);
            Body body = doc.MainDocumentPart.Document.Body;
            if (body == null)
                throw new Exception("Document body is null");
            AddHyperlinkPart(doc, papers);
            Console.WriteLine("Creating Published Papers (P01 Projects & Cores) report...");

            using (doc)
            {
                // apply footer
                XMLUtilities.ApplyFooter(doc, "Generated on " + DateTime.Today.ToString("ddMMMyyyy"));

                ParagraphBorders paragraphBorders1 = new ParagraphBorders();
                TopBorder topBorder1 = new TopBorder() { Val = BorderValues.Single, Color = "auto", Size = (UInt32Value)4U, Space = (UInt32Value)0U };
                paragraphBorders1.Append(topBorder1);

                doc.MainDocumentPart.FooterParts.FirstOrDefault().Footer.Descendants<ParagraphProperties>().FirstOrDefault().Append(paragraphBorders1);

                // title
                Paragraph p1 = XMLUtilities.NewParagraph("P01 Projects & Cores Published Paper List", JustificationValues.Center, "28", "Arial");
                p1.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p1);
                Paragraph p2 = XMLUtilities.NewParagraph("Date: " + DateTime.Today.ToString("MMM d, yyyy"), JustificationValues.Center, "28", "Arial");
                p2.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p2);
                Paragraph p3 = XMLUtilities.NewParagraph("Total = " + papers.Count(), JustificationValues.Center, "28", "Arial");
                p3.Descendants<RunProperties>().FirstOrDefault().Append(new Bold());
                body.Append(p3);


                Paragraph datasets = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new ParagraphBorders(new BottomBorder() { Val = BorderValues.Single, Color = "000000", Size = 6, Space = 1 }));
                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial" });
                rPr.Append(new FontSize() { Val = "21" });
                Run run = new Run(rPr);
                run.Append(new Text("Datasets: 4CV1-5, NZL1-6, KRA1-5, JP1-4, P01-P2-Products, P01-P3-Youth, P01-P4-ETM, P01-P5-Modelling, P01-Pilot Study, P01-X-Country, P01-AC, P01-DMC") { Space = SpaceProcessingModeValues.Preserve });
                datasets.Append(pPr, run);
                body.Append(datasets);


                // create TOC
                Paragraph tocheading = new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId() { Val = "Heading1" }),
                    new Run(new Text("Table of Contents"))
                );

                body.Append(tocheading, TOCHeading1());

                body.Append(XMLUtilities.Heading1Para($"Published = {papers.Count}"));

                var paperDictionary = GroupByCountryGroup(papers);

                // list publications by country
                var fourcvPapers = paperDictionary[PaperGroup.FourC];
              
                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.FourC], "4CV");

                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.Japan], "JP");

                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.Korea], "KRA");

                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.NewZealand], "NZL");

                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.P01], "P01");

                CreateCountrySectionPublished(body, paperDictionary[PaperGroup.CrossCountry], "Cross-country");

                foreach (Text t in body.Descendants<Text>())
                {
                    t.Text = XMLUtilities.ReplaceHexadecimalSymbols(t.Text);
                }
            }

            OutputReport(filepath);
        }

        /// <summary>
        /// Convert a plain text string into a sequence of OpenXML Paragraph elements.
        /// - Two-or-more consecutive newlines -> new paragraph.
        /// - Single newline -> line break within paragraph.
        /// - U+2029 (Paragraph Separator) treated as paragraph break.
        /// - U+2028 (Line Separator) treated as line break.
        /// - Tabs become TabChar.
        /// - Leading/trailing spaces preserved.
        /// </summary>
        static IEnumerable<Paragraph> TextToParagraphs(string text)
        {
            if (text == null) yield break;
            if (text.Length == 0)
            {
                yield return new Paragraph();
                yield break;
            }

            // normalize CRLF to single \n for easier processing
            text = text.Replace("\r\n", "\n").Replace("\r", "\n");

            // treat two-or-more consecutive \n as paragraph separators
            // also treat Unicode paragraph separator \u2029 as paragraph break
            var paragraphSplitRegex = new Regex(@"\n{2,}|\u2029", RegexOptions.Compiled);

            var paraParts = paragraphSplitRegex.Split(text);

            // For each paragraph chunk, split single-line separators (single \n or U+2028) into lines
            foreach (var paraChunk in paraParts)
            {
                // If chunk is empty (possible when text starts/ends with para separators) produce empty paragraph
                if (paraChunk.Length == 0)
                {
                    yield return new Paragraph();
                    continue;
                }

                var paragraph = new Paragraph();
                // split on single newlines or U+2028 (line separator)
                var lineSplitRegex = new Regex(@"\n|\u2028", RegexOptions.Compiled);
                var lines = lineSplitRegex.Split(paraChunk);

                for (int i = 0; i < lines.Length; i++)
                {
                    var line = lines[i] ?? string.Empty;

                    // If line contains tabs, split into runs containing text and TabChar elements
                    if (line.Contains("\t"))
                    {
                        var parts = line.Split('\t');
                        for (int pi = 0; pi < parts.Length; pi++)
                        {
                            var partText = parts[pi] ?? string.Empty;
                            var run = new Run(new Text(partText) { Space = SpaceProcessingModeValues.Preserve });
                            paragraph.Append(run);

                            // if not last part, append a TabChar
                            if (pi < parts.Length - 1)
                                paragraph.Append(new Run(new TabChar()));
                        }
                    }
                    else
                    {
                        // Single run for the line. Preserve spaces.
                        var run = new Run(new Text(line) { Space = SpaceProcessingModeValues.Preserve });
                        paragraph.Append(run);
                    }

                    // If this is not the last line in this paragraph chunk, insert a line break
                    if (i < lines.Length - 1)
                    {
                        paragraph.Append(new Run(new Break())); // <w:br/>
                    }
                }

                yield return paragraph;
            }
        }

            /// <summary>
            /// Adds a section for the specified country including in-progress, submitted, and in-press paper lists
            /// </summary>
            /// <param name="body"></param>
            /// <param name="papers"></param>
            /// <param name="sectionName"></param>
            static void CreateCountrySection(Body body, List<ITCPublishedPaper> papers, string sectionName)
        {
            var inprogress = papers.Where(x => x.Status.ID == 2);
            var submitted = papers.Where(x => x.Status.ID == 4);
            var inpress = papers.Where(x => x.Status.ID == 5);

            body.Append(XMLUtilities.Heading1Para($"{sectionName} Total = {papers.Count()}"));

            string heading = $"In-Progress = {inprogress.Count()}";
            ListPapersTitleAuthor(body, inprogress, heading);


            heading = $"Submitted = {submitted.Count()}";
            ListPapersTitleAuthor(body, submitted, heading);


            heading = $"In-Press = {inpress.Count()}";
            ListPapersTitleAuthor(body, inpress, heading);
        }

        static void CreateCountrySectionPublished(Body body, List<ITCPublishedPaper> papers, string sectionName)
        {
            body.Append(XMLUtilities.Heading2Para($"{sectionName} Total = {papers.Count()}"));


            ListPapersCitation(body, papers);
        }

        static void ListPapersTitleAuthor(Body body, IEnumerable<ITCPaper> papers, string heading = "Heading")
        {
            Paragraph headingPara = new Paragraph();
            ParagraphProperties headingpPr = new ParagraphProperties();
            headingpPr.ParagraphStyleId = new ParagraphStyleId() { Val = "Heading2" };
            headingPara.Append(headingpPr);

            headingPara.Append(new Run(new Text(heading)));

            body.Append(headingPara);

            foreach (ITCPaper p in papers)
            {
                Paragraph citation = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new KeepLines());
                SpacingBetweenLines spacing = new SpacingBetweenLines() { Line = "240", LineRule = LineSpacingRuleValues.Auto, Before = "240", After = "240" };
                pPr.Append(spacing);
                pPr.Append(new NumberingProperties(new NumberingLevelReference() { Val = 0 }, new NumberingId() { Val = numberingId }));
                pPr.Append(new Indentation() { Left = "900" });
                citation.Append(pPr);

                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" });
                rPr.Append(new FontSize() { Val = "20" });

                Run run = AddBoldRun();
                run.Append(new Text() { Text = "Lead Author: ", Space = SpaceProcessingModeValues.Preserve });
                Run run2 = new Run((RunProperties)rPr.Clone(), new Text(p.LeadAuthor.NameRev()));

                Run run3 = AddBoldRun();
                run3.Append(new Text("Title: ") { Space = SpaceProcessingModeValues.Preserve });
                Run run4 = new Run((RunProperties)rPr.Clone(), new Text(p.Title));

                Run run5 = AddBoldRun();
                run5.Append(new Text("Data: ") { Space = SpaceProcessingModeValues.Preserve });
                Run run6 = new Run((RunProperties)rPr.Clone(), new Text(string.Join(", ", p.DataUsed.Select(x => x.DataUsed))));

                citation.Append(run);
                citation.Append(run2);
                citation.Append(new Break());
                citation.Append(run3);
                citation.Append(run4);
                citation.Append(new Break());
                citation.Append(run5);
                citation.Append(run6);

                body.Append(citation);

                if (!string.IsNullOrEmpty(p.Description))
                {
                    citation.Append(new Break());

                    Run run7 = AddBoldRun();
                    run7.Append(new Text("Description: ") { Space = SpaceProcessingModeValues.Preserve });
                    citation.Append(run7);
                    var description = TextToParagraphs(p.Description).ToList();

                    foreach (Paragraph para in description)
                    {
                        var runs = para.Elements<Run>();
                        foreach (Run r in runs)
                        {
                            r.RunProperties = (RunProperties)rPr.Clone();
                            Run r2 = (Run)r.Clone();
                            citation.Append(r2);
                        }
                        
                    }
                }               
            }
            numberingId++;
        }

        static void ListPapersCitation(Body body, IEnumerable<ITCPublishedPaper> papers)
        {
            foreach (ITCPublishedPaper p in papers)
            {
                Paragraph citation = new Paragraph();
                ParagraphProperties pPr = new ParagraphProperties();
                pPr.Append(new KeepLines());
                SpacingBetweenLines spacing = new SpacingBetweenLines() { Line = "240", LineRule = LineSpacingRuleValues.Auto, Before = "240", After = "240" };
                pPr.Append(spacing);
                pPr.Append(new NumberingProperties(new NumberingLevelReference() { Val = 0 }, new NumberingId() { Val = numberingId }));
                pPr.Append(new Indentation() { Left = "900" });



                citation.Append(pPr);

                RunProperties rPr = new RunProperties();
                rPr.Append(new RunFonts() { Ascii = "Arial", HighAnsi = "Arial" });
                rPr.Append(new FontSize() { Val = "20" });

                // citation
                RunProperties rPrCitation = (RunProperties)rPr.Clone();
                if (p.GetPublicationDate() >= DateTime.Today.AddMonths(-2))
                    {
                    rPrCitation.Append(new Highlight() {  Val = HighlightColorValues.Yellow});
                }
                Run run = new Run(rPrCitation);
                run.Append(new Text() { Text = p.GetCitation(CitationStyle.ITCAPA), Space = SpaceProcessingModeValues.Preserve });

                citation.Append(run);

                // link 
                if (!string.IsNullOrEmpty(p.Link))
                {
                    Paragraph linkPara = new Paragraph();
                    ParagraphProperties pPr2 = new ParagraphProperties();
                    SpacingBetweenLines spacing2 = new SpacingBetweenLines() { Line = "240", LineRule = LineSpacingRuleValues.Auto, Before = "240", After = "240" };
                    pPr2.Append(spacing2);
                    linkPara.Append(pPr2);

                    Hyperlink link = new Hyperlink() { History = true, Id = "paperLink" + p.ID };
                    Run linkRun = new Run();
                    RunProperties linkRunProps = new RunProperties();
                    linkRunProps.Append(new RunStyle() { Val = "Hyperlink" });
                    linkRunProps.Append(new RunFonts() { Ascii = "Arial", HighAnsi = "Arial", ComplexScript = "Arial" });
                    linkRunProps.Append(new FontSize() { Val = "22" });
                    linkRun.Append(linkRunProps);
                    linkRun.Append(new Text("Link"));
                    link.Append(linkRun);
                    citation.Append(new Break());
                    citation.Append(link);
                }

                // datasets
                Run run3 = AddBoldRun();
                run3.Append(new Text("Data: ") { Space = SpaceProcessingModeValues.Preserve });
                Run run4 = new Run((RunProperties)rPr.Clone(), new Text(p.ListDataUsed()));

                citation.Append(new Break());
                citation.Append(run3);
                citation.Append(run4);

                body.Append(citation);
            }
            numberingId++;
        }

        static void OutputReport(string filepath)
        {
            //create an instance of Word
            Word.Application appWord = new Word.Application
            {
                Visible = false
            };

            // open the document
            Word.Document docReport = appWord.Documents.Open(filepath);

            // update TOC
            docReport.TablesOfContents[1].Update();
            Word.Section sec = docReport.Sections[1];
            // add page numbers
            sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers.Add(Word.WdPageNumberAlignment.wdAlignPageNumberRight, true);

            // format tags
            ReportFormatting formatting = new ReportFormatting();
            formatting.FormatTags(appWord, docReport, false);
            docReport.Save();
            // show the document
            appWord.Visible = true;
        }

        private static List<ITCPublishedPaper> GetData(ReportType reportType)
        {
            switch (reportType)
            {
                // exclude P01, 4CV, KRA, JP, NZL
                case ReportType.NonP01InProgress:
                    return unpublishedPapers.Where(x => !x.DataUsed.Any(y => y.DataUsed.StartsWith("P01")) &&
                                                       !x.DataUsed.Any(y => y.DataUsed.StartsWith("4CV")) &&
                                                       !x.DataUsed.Any(y => y.DataUsed.StartsWith("KRA")) &&
                                                       !x.DataUsed.Any(y => y.DataUsed.StartsWith("JP")) &&
                                                       !x.DataUsed.Any(y => y.DataUsed.StartsWith("NZL"))).Select(x => new ITCPublishedPaper(x)).ToList();
                // exclude P01 but keep the other P01 datasets
                case ReportType.Projects2to4InProgress:
                    return unpublishedPapers.Where(x => x.DataUsed.Any(y => y.DataUsed.StartsWith("P01")) &&
                                                       !x.DataUsed.Any(y => y.DataUsed.Equals("P01"))).Select(x => new ITCPublishedPaper(x)).ToList();
                // include only P01, 4CV, KRA, JP, NZL
                case ReportType.P01InProgress:
                    return unpublishedPapers.Where(x => x.DataUsed.Any(y => y.DataUsed.Equals("P01")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("4CV")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("KRA")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("JP")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("NZL"))).Select(x => new ITCPublishedPaper(x)).ToList();
                // include only P01, 4CV, KRA, JP, NZL
                case ReportType.P01Published:
                    return publishedPapers.Where(x => x.DataUsed.Any(y => y.DataUsed.StartsWith("P01")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("4CV")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("KRA")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("JP")) ||
                                                       x.DataUsed.Any(y => y.DataUsed.StartsWith("NZL"))).ToList();
                default:
                    return new List<ITCPublishedPaper>();
            }
        }
       

        
        


        private static PaperGroup GetPaperGroup(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return PaperGroup.Unknown;

            var countries = paper.DataUsed
                .Select(d => NormalizeCountry(d.Country))
                .Where(c => !string.IsNullOrEmpty(c))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (countries.All(c => c is "4C" or "4CV"))
                return PaperGroup.FourC;

            if (countries.All(c => c is "KR" or "KRA" or "KOR"))
                return PaperGroup.Korea;

            if (countries.All(c => c == "JP"))
                return PaperGroup.Japan;

            if (countries.All(c => c == "P01"))
                return PaperGroup.P01;

            if (countries.All(c => c is "NZ" or "NZL"))
                return PaperGroup.NewZealand;

            return PaperGroup.CrossCountry;
        }

        private static string NormalizeCountry(string country)
        {
            if (string.IsNullOrWhiteSpace(country))
                return string.Empty;

            var c = country.Trim().ToUpperInvariant();

            if (c.StartsWith("4CV") || c.StartsWith("4C"))
                return "4C";
            if (c.StartsWith("KRA") || c.StartsWith("KOR") || c.StartsWith("KR"))
                return "KR";
            if (c.StartsWith("NZL") || c.StartsWith("NZ"))
                return "NZ";
            if (c.StartsWith("JP"))
                return "JP";
            if (c.StartsWith("P01"))
                return "P01";

            return c; // keep unknown country code
        }


        public static bool Is4COnly(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            var dataUsedStrings = paper.DataUsed
                .Select(d => d.DataUsed?.ToUpper() ?? string.Empty)
                .ToList();

            // Must have at least one 4C/4CV
            bool has4C = dataUsedStrings.Any(d => d.StartsWith("4C") || d.StartsWith("4CV"));

            // Must NOT have any disallowed prefixes
            bool hasExcluded = dataUsedStrings.Any(d =>
                d.StartsWith("KR") ||
                d.StartsWith("KOR") ||
                d.StartsWith("KRA") ||
                d.StartsWith("JP") ||
                d.StartsWith("NZ") ||
                d.StartsWith("NZL") ||
                d.StartsWith("P01"));

            return has4C && !hasExcluded;
        }

        public static bool IsJPOnly(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            var dataUsedStrings = paper.DataUsed
                .Select(d => d.DataUsed?.ToUpper() ?? string.Empty)
                .ToList();

            // Must have at least one 4C/4CV
            bool has4C = dataUsedStrings.Any(d => d.StartsWith("JP"));

            // Must NOT have any disallowed prefixes
            bool hasExcluded = dataUsedStrings.Any(d =>
                d.StartsWith("KR") ||
                d.StartsWith("KOR") ||
                d.StartsWith("KRA") ||
                d.StartsWith("4C") ||
                d.StartsWith("NZ") ||
                d.StartsWith("NZL") ||
                d.StartsWith("P01"));

            return has4C && !hasExcluded;
        }

        public static bool IsKROnly(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            var dataUsedStrings = paper.DataUsed
                .Select(d => d.DataUsed?.ToUpper() ?? string.Empty)
                .ToList();

            // Must have at least one 4C/4CV
            bool has4C = dataUsedStrings.Any(d => d.StartsWith("KR") || d.StartsWith("KOR") || d.StartsWith("KRA"));

            // Must NOT have any disallowed prefixes
            bool hasExcluded = dataUsedStrings.Any(d =>
                d.StartsWith("JP") ||
                d.StartsWith("4C") ||
                d.StartsWith("NZ") ||
                d.StartsWith("NZL") ||
                d.StartsWith("P01"));

            return has4C && !hasExcluded;
        }

        public static bool IsNZOnly(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            var dataUsedStrings = paper.DataUsed
                .Select(d => d.DataUsed?.ToUpper() ?? string.Empty)
                .ToList();

            // Must have at least one 4C/4CV
            bool has4C = dataUsedStrings.Any(d => d.StartsWith("NZ") || d.StartsWith("NZL"));

            // Must NOT have any disallowed prefixes
            bool hasExcluded = dataUsedStrings.Any(d =>
                d.StartsWith("JP") ||
                d.StartsWith("4C") ||
                d.StartsWith("KR") ||
                d.StartsWith("KOR") ||
                d.StartsWith("KRA") ||
                d.StartsWith("P01"));

            return has4C && !hasExcluded;
        }

        public static bool IsP01Only(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            var dataUsedStrings = paper.DataUsed
                .Select(d => d.DataUsed?.ToUpper() ?? string.Empty)
                .ToList();

            // Must have at least one 4C/4CV
            bool has4C = dataUsedStrings.Any(d => d.StartsWith("P01"));

            // Must NOT have any disallowed prefixes
            bool hasExcluded = dataUsedStrings.Any(d =>
                d.StartsWith("JP") ||
                d.StartsWith("4C") ||
                d.StartsWith("KR") ||
                d.StartsWith("KOR") ||
                d.StartsWith("KRA") ||
                d.StartsWith("NZ"));

            return has4C && !hasExcluded;
        }

        public static bool IsCrossCountry(ITCPaper paper)
        {
            if (paper?.DataUsed == null || paper.DataUsed.Count == 0)
                return false;

            return !(Is4COnly(paper) || IsKROnly(paper) || IsNZOnly(paper) || IsJPOnly(paper) || IsP01Only(paper));
        }

        private static Dictionary<PaperGroup, List<ITCPublishedPaper>> GroupByCountryGroup(IEnumerable<ITCPublishedPaper> papers)
        {
            return papers
                .GroupBy(p => GetPaperGroup(p))
                .ToDictionary(g => g.Key, g => g.ToList());
        }

        #region OpenXML Methods
        static int GetNumberingId()
        {
            numberingId++;
            return numberingId;
        }

        private static WordprocessingDocument CreateDocument(string path)
        {
            WordprocessingDocument doc;
            doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
            doc.AddMainDocumentPart();

            AddStylesPart(doc);

            AddNumberingPart(doc.MainDocumentPart);


            numberingPart = doc.MainDocumentPart.NumberingDefinitionsPart;

            //AddHyperlinkPart(doc);

            doc.MainDocumentPart.Document = new Document();
            Body body = new Body();
            doc.MainDocumentPart.Document.Append(body);

            SectionProperties sectionProps = new SectionProperties();
            PageMargin pageMargin = new PageMargin() { Top = 850, Right = (UInt32Value)850U, Bottom = 992, Left = (UInt32Value)1020U, Header = (UInt32Value)720U, Footer = (UInt32Value)720U, Gutter = (UInt32Value)0U };
            sectionProps.Append(pageMargin);
            body.Append(sectionProps);
            return doc;
        }

        public static void AddNumberingPart(MainDocumentPart part)
        {
            NumberingDefinitionsPart numberingPart;
            numberingPart = part.AddNewPart<NumberingDefinitionsPart>("NumberingPart1");
            string folder = AppContext.BaseDirectory;
            using (StreamReader streamReader = new StreamReader(folder + "\\numbering.xml"))
            using (StreamWriter streamWriter = new StreamWriter(numberingPart.GetStream(FileMode.Create)))
            {
                streamWriter.Write(streamReader.ReadToEnd());
            }
        }

        public static void AddStylesPart(WordprocessingDocument doc)
        {
            StyleDefinitionsPart part;
            part = doc.MainDocumentPart.AddNewPart<StyleDefinitionsPart>();
            Styles root = new Styles();

            root.Append(StylesHelper.Heading1Style());
            root.Append(StylesHelper.Heading2Style());
            root.Append(StylesHelper.HyperlinkStyle());

            root.Save(part);

        }

        static Run AddBoldRun()
        {
            Run run = new Run();
            RunProperties rPr = new RunProperties();
            rPr.Append(new RunFonts() { Ascii = "Arial" });
            rPr.Append(new FontSize() { Val = "20" });
            rPr.Append(new Bold());
            run.Append(rPr);
            return run;
        }

        

        static Paragraph TOCHeading1()
        {
            return new Paragraph(
                        new Run(
                            // This is the TOC field code
                            new FieldChar() { FieldCharType = FieldCharValues.Begin },
                            new FieldCode(" TOC \\o \"1-3\" \\h \\z \\u ") { Space = SpaceProcessingModeValues.Preserve },
                            new FieldChar() { FieldCharType = FieldCharValues.Separate },
                            new Text("Table of Contents will be generated here"),
                            new FieldChar() { FieldCharType = FieldCharValues.End }
                        )
                    );
        }

        public static void AddHyperlinkPart(WordprocessingDocument doc, List<ITCPublishedPaper> papers)
        {
            //create a relationship for each report's link
            foreach (ITCPublishedPaper p in papers)
            {
                if (string.IsNullOrEmpty(p.Link))
                    continue;

                try
                {
                    doc.MainDocumentPart.AddHyperlinkRelationship(new Uri(p.Link), true, "paperLink" + p.ID);
                }
                catch
                {

                }
            }
        }
        #endregion
    }
}

