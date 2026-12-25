using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Waher.Events;
using Waher.Events.Console;
using Waher.Persistence;
using Waher.Persistence.Files;
using Waher.Runtime.Inventory;
using Waher.Runtime.Inventory.Loader;
using Waher.Runtime.Text;

namespace TAG.Content.Microsoft.Test
{
	[TestClass]
	public class WordTests
	{
		private static FilesProvider? filesProvider = null;
		private static string? inputFolder;
		private static string? outputFolder;
		private static string? expectedFolder;

		[AssemblyInitialize]
		public static async Task AssemblyInitialize(TestContext _)
		{
			new Waher.Content.Semantic.RdfCodec();

			// Create inventory of available classes.
			TypesLoader.Initialize();

			Log.Register(new ConsoleEventSink());

			if (!Database.HasProvider)
			{
				filesProvider = await FilesProvider.CreateAsync("Data", "Default", 8192, 1000, 8192, Encoding.UTF8, 10000, true);
				Database.Register(filesProvider);
			}

			await Types.StartAllModules(10000);
		}

		[AssemblyCleanup]
		public static async Task AssemblyCleanup()
		{
			await Types.StopAllModules();

			if (filesProvider is not null)
			{
				await filesProvider.DisposeAsync();
				filesProvider = null;
			}
		}

		[ClassInitialize]
		public static Task ClassInitialize(TestContext _)
		{
			inputFolder = Path.Combine(Environment.CurrentDirectory, "Documents");
			outputFolder = Path.Combine(Environment.CurrentDirectory, "Output");
			expectedFolder = Path.Combine(Environment.CurrentDirectory, "Expected", "Markdown");

			if (!Directory.Exists(outputFolder))
				Directory.CreateDirectory(outputFolder);

			return Task.CompletedTask;
		}

		[TestMethod]
		[DataRow("SimpleText")]
		[DataRow("Paragraphs")]
		[DataRow("Sections")]
		[DataRow("Tables")]
		[DataRow("Lists")]
		[DataRow("TableOfContents")]
		[DataRow("Figures")]
		[DataRow("Frames")]
		[DataRow("Notes")]
		[DataRow("Fields")]
		[DataRow("MultiParagraphList")]
		[DataRow("TablesAndNotes")]
		[DataRow("Values")]
		public void Convert_To_Markdown(string FileName)
		{
			Assert.IsNotNull(inputFolder);
			Assert.IsNotNull(outputFolder);
			Assert.IsNotNull(expectedFolder);

			string InputFileName = Path.Combine(inputFolder, FileName + ".docx");
			string OutputFileName = Path.Combine(outputFolder, FileName + ".md");
			string ExpectedFileName = Path.Combine(expectedFolder, FileName + ".md");

			WordUtilities.ConvertWordToMarkdown(InputFileName, OutputFileName);

			if (File.Exists(ExpectedFileName))
				AssertAsExpected(File.ReadAllText(OutputFileName), File.ReadAllText(ExpectedFileName));
		}

		[TestMethod]
		[DataRow("Values", "sv-SE")]
		[DataRow("Values", "es-CL")]
		[DataRow("Values", "en-US")]
		public void Convert_To_Markdown_Encoded_Values(string FileName, string Culture)
		{
			Assert.IsNotNull(inputFolder);
			Assert.IsNotNull(expectedFolder);

			string InputFileName = Path.Combine(inputFolder, FileName + ".docx");
			string ExpectedFileName = Path.Combine(expectedFolder, FileName + ".Encoded.md");
			string Output = WithCulture(Culture, () => WordUtilities.ExtractAsMarkdown(InputFileName, true, out _));

			AssertAsExpected(Output, File.ReadAllText(ExpectedFileName));
		}

		[TestMethod]
		[DataRow("2026-12-24", "yyyy-MM-dd", "sv-SE", "2026-12-24T00:00:00", ParameterType.Date, "2026-12-24", DisplayName = "Stored without Z")]
		[DataRow("2026-12-31", "yyyy-MM-dd", "sv-SE", "2020-01-01T00:00:00Z", ParameterType.Date, "2026-12-31", DisplayName = "Text replaced, but not the stored date")]
		[DataRow("24-12-2026", "DD-MM-YYYY", "es-CL", null, ParameterType.Date, "2026-12-24", DisplayName = "Not stored, format in upper case")]
		[DataRow("01/02/2026", "dd/MM/yyyy", "sv-SE", null, ParameterType.Date, "2026-02-01", DisplayName = "Not stored, separator of another language")]
		[DataRow("24 de diciembre de 2026", "d' de 'MMMM' de 'yyyy", "es-CL", null, ParameterType.Date, "2026-12-24", DisplayName = "Not stored, Spanish")]
		[DataRow("den 24 december 2026", "'den 'd MMMM yyyy", "sv-SE", null, ParameterType.Date, "2026-12-24", DisplayName = "Not stored, Swedish")]
		[DataRow("24 December 2026", "yyyy-MM-dd", "en-US", null, ParameterType.Date, "2026-12-24", DisplayName = "Not stored, another format")]
		[DataRow("3:30 PM", "h:mm AM/PM", "en-US", null, ParameterType.Time, "15:30:00", DisplayName = "Not stored, time")]
		[DataRow("24/12/2569", "d/M/yyyy", "th-TH", "2026-12-24T00:00:00Z", ParameterType.Date, "2026-12-24", DisplayName = "Buddhist calendar")]
		[DataRow("12:30", "yyyy-MM-dd", "sv-SE", null, ParameterType.Date, @"12\:30", DisplayName = "Time instead of a date")]
		[DataRow("maj", "yyyy-MM-dd", "sv-SE", null, ParameterType.Date, "maj", DisplayName = "Month instead of a date")]
		[DataRow("2026-12-24", "HH:mm", "sv-SE", null, ParameterType.Time, "", DisplayName = "Date instead of a time")]
		[DataRow("15", "HH:mm", "sv-SE", null, ParameterType.Time, "", DisplayName = "Number instead of a time")]
		[DataRow("2026-12-24 15", "yyyy-MM-dd HH:mm", "sv-SE", null, ParameterType.DateTime, "", DisplayName = "Number instead of a time after a date")]
		public void Encoded_Date_Control(string Text, string Format, string Language, string? Stored, ParameterType ExpectedType, string Expected)
		{
			SdtContentDate Date = new(new DateFormat() { Val = Format }, new LanguageId() { Val = Language });

			if (Stored is not null)
				Date.FullDate = new DateTimeValue() { InnerText = Stored };

			ParameterInformation Parameter = GetParameter(new SdtRun(
				new SdtProperties(new SdtAlias() { Val = "Test" }, Date),
				new SdtContentRun(new Run(new Text(Text)))), "en-US");

			Assert.AreEqual(ExpectedType, Parameter.Type);
			Assert.AreEqual(Expected, Parameter.Values[0]);
		}

		[TestMethod]
		[DataRow("1,5", "", "en-US", "1.5")]
		[DataRow("-0,125", "", "en-US", "-0.125")]
		[DataRow("\u22121.5", "", "es-CL", "-1.5")]
		[DataRow("12.500,75", "", "en-US", "12500.75")]
		[DataRow("12,500.75", "", "es-CL", "12500.75")]
		[DataRow("12 500,75", "", "en-US", "12500.75")]
		[DataRow("12\u00A0500,75", "", "es-CL", "12500.75")]
		[DataRow("12'500.75", "", "sv-SE", "12500.75")]
		[DataRow("1.234.567", "", "en-US", "1234567")]
		[DataRow("1234,567", "", "en-US", "1234.567")]
		[DataRow("12.500", "", "es-CL", "12500", DisplayName = "Only separator is the group separator of the computer")]
		[DataRow("12.500", "", "en-US", "12.500", DisplayName = "Only separator is the decimal separator of the computer")]
		[DataRow("12.500", "#.##0", "en-US", "12500", DisplayName = "Only separator is a group separator in the format")]
		[DataRow("12,500", "#.##0,000", "en-US", "12.500", DisplayName = "Only separator is a decimal separator in the format")]
		[DataRow("12,500", "#,##0.00", "es-CL", "12500", DisplayName = "Only separator is not the decimal separator in the format")]
		[DataRow("10%", "0%", "en-US", "10%", DisplayName = "Percent, not changed")]
		[DataRow("1.2.3", "", "en-US", "1.2.3", DisplayName = "Not a number, not changed")]
		public void Encoded_Number_Field(string Text, string Format, string Culture, string Expected)
		{
			ParameterInformation Parameter = GetFieldParameter(TextBoxFormFieldValues.Number, Text, Format, Culture);

			Assert.AreEqual(ParameterType.Number, Parameter.Type);
			Assert.AreEqual(Expected, Parameter.Values[0]);
		}

		[TestMethod]
		[DataRow("24 augusti 2026", "d MMMM yyyy", "sv-SE", ParameterType.Date, "2026-08-24")]
		[DataRow("24 augusti 2026", "d MMMM yyyy", "en-US", ParameterType.Date, "24 augusti 2026", DisplayName = "Month in another language, not changed")]
		[DataRow("2026-12-24 15:30", "yyyy-MM-dd HH:mm", "es-CL", ParameterType.DateTime, "2026-12-24T15:30:00.000")]
		[DataRow("3:30:00 PM", "h:mm:ss am/pm", "sv-SE", ParameterType.Time, "15:30:00")]
		[DataRow("3:30:00 ", "h:mm:ss am/pm", "sv-SE", ParameterType.Time, "", DisplayName = "Written by Word on a Swedish computer, without AM or PM")]
		public void Encoded_Date_Field(string Text, string Format, string Culture, ParameterType ExpectedType, string Expected)
		{
			ParameterInformation Parameter = GetFieldParameter(TextBoxFormFieldValues.Date, Text, Format, Culture);

			Assert.AreEqual(ExpectedType, Parameter.Type);
			Assert.AreEqual(Expected, Parameter.Values[0]);
		}

		private static ParameterInformation GetFieldParameter(TextBoxFormFieldValues Type, string Text, string Format, string Culture)
		{
			TextInput Input = new(new TextBoxFormFieldType() { Val = Type }, new DefaultTextBoxFormFieldString() { Val = Text });

			if (!string.IsNullOrEmpty(Format))
				Input.Append(new Format() { Val = Format });

			return GetParameter(new Run(new FieldChar(new FormFieldData(new FormFieldName() { Val = "Test" }, Input))
			{
				FieldCharType = FieldCharValues.Begin
			}), Culture);
		}

		private static ParameterInformation GetParameter(OpenXmlElement Content, string Culture)
		{
			using MemoryStream ms = new();
			using WordprocessingDocument Doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document);

			Doc.AddMainDocumentPart().Document = new Document(new Body(new Paragraph(Content)));

			string Markdown = WithCulture(Culture, () => WordUtilities.ExtractAsMarkdown(Doc, string.Empty, true, out _));

			Assert.IsTrue(ContractUtilities.ExtractParameters(ref Markdown, out Dictionary<string, ParameterInformation> Parameters));

			return Parameters["Test"];
		}

		private static string WithCulture(string Culture, Func<string> Callback)
		{
			CultureInfo Previous = CultureInfo.CurrentCulture;

			try
			{
				CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(Culture);
				return Callback();
			}
			finally
			{
				CultureInfo.CurrentCulture = Previous;
			}
		}

		private static void AssertAsExpected(string Output, string Expected)
		{
			if (Expected != Output)
			{
				StringBuilder Error = new();

				Error.AppendLine("Output not as expected.");
				Error.AppendLine();

				foreach (Step<string> Change in Difference.AnalyzeRows(Output, Expected).Steps)
				{
					switch (Change.Operation)
					{
						case EditOperation.Insert:
							foreach (string Row in Change.Symbols)
							{
								Error.Append("+ ");
								Error.AppendLine(Row);
							}
							break;

						case EditOperation.Delete:
							foreach (string Row in Change.Symbols)
							{
								Error.Append("- ");
								Error.AppendLine(Row);
							}
							break;
					}
				}

				Assert.Fail(Error.ToString());
			}
		}
	}
}