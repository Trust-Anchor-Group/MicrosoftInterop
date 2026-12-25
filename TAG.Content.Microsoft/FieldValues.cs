using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Waher.Content.Xml;

namespace TAG.Content.Microsoft
{
	/// <summary>
	/// Encodes dates, times and numbers in content controls and form fields in Word documents as in XML, regardless of how they are
	/// displayed in the documents.
	/// </summary>
	internal static class FieldValues
	{
		private static readonly char[] dateParts = new char[] { 'd', 'M', 'y' };
		private static readonly char[] timeParts = new char[] { 'h', 'H' };
		private static readonly char[] separators = new char[] { '.', ',' };
		private static readonly Regex literalParts = new Regex("'[^']*'|\"[^\"]*\"", RegexOptions.Compiled);
		private static readonly Regex differentParts = new Regex("'[^']*'|\"[^\"]*\"|am/pm|[dy/:]", RegexOptions.Compiled | RegexOptions.IgnoreCase);
		private static readonly Regex numbers = new Regex(@"^(?'Sign'[-+\u2212]?)\s*((?'Integer'[1-9]\d{0,2}(?'Group'[.,'\u2019\s])\d{3}(\k'Group'\d{3})*)|(?'Integer'\d+))((?!\k'Group')[.,](?'Fraction'\d+))?$",
			RegexOptions.Compiled | RegexOptions.ExplicitCapture);

		/// <summary>
		/// Tries to encode the value of a date control.
		/// </summary>
		/// <param name="Content">Content of the control.</param>
		/// <param name="Type">Type of value: a date, a time or both, depending on what the control displays.</param>
		/// <param name="Value">Encoded value, or null if the control is empty, or if it does not contain a date.</param>
		/// <returns>If the control is a date control.</returns>
		public static bool TryEncode(SdtContentRun Content, out ParameterType Type, out string Value)
		{
			SdtProperties Properties = Content.Parent?.GetFirstChild<SdtProperties>();
			SdtContentDate Control = Properties?.GetFirstChild<SdtContentDate>();

			Type = ParameterType.Date;
			Value = null;

			if (Control is null)
				return false;

			string Format = ToCustomFormat(Control.DateFormat?.Val?.Value ?? string.Empty);
			Type = GetType(Format);

			ShowingPlaceholder Placeholder = Properties.GetFirstChild<ShowingPlaceholder>();
			if (!(Placeholder is null) && (Placeholder.Val?.Value ?? true))
				return true;    // The control is empty, but Word keeps the date it contained before it was cleared.

			StringBuilder sb = new StringBuilder();

			foreach (Text Text in Content.Descendants<Text>())
				sb.Append(Text.Text);

			DateTime? Stored = null;

			// Word adds a Z to the date and time entered, without converting it to UTC. It must be read as written.
			if (DateTimeOffset.TryParse(Control.FullDate?.InnerText, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTimeOffset TP))
				Stored = TP.DateTime;

			if (TryParse(sb.ToString().Trim(), Format, GetCulture(Control.LanguageId?.Val?.Value), Type, Stored, out DateTime Date))
				Value = Encode(Date, Type);

			return true;
		}

		/// <summary>
		/// Tries to encode the default value of a form field containing a date or a number.
		/// </summary>
		/// <param name="Field">Start of the form field.</param>
		/// <param name="Type">Type of value. If the field contains a date, the type depends on what the field displays: a date, a time or
		/// both.</param>
		/// <param name="Value">Encoded value, or null if it was not possible to interpret the default value with certainty.</param>
		/// <returns>If the form field contains a date or a number, and if it has a format or a default value.</returns>
		public static bool TryEncode(FieldChar Field, ref ParameterType Type, out string Value)
		{
			TextInput Input = Field.GetFirstChild<FormFieldData>()?.GetFirstChild<TextInput>();
			string Text = Input?.DefaultTextBoxFormFieldString?.Val?.Value?.Trim() ?? string.Empty;
			string Format = Input?.Format?.Val?.Value ?? string.Empty;

			Value = null;

			switch (Type)
			{
				case ParameterType.Date:
					if (string.IsNullOrEmpty(Format))
						return false;

					Format = ToCustomFormat(Format);
					Type = GetType(Format);

					if (DateTime.TryParseExact(Text, Format, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out DateTime TP) ||
						DateTime.TryParseExact(Text, Format, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out TP))
					{
						Value = Encode(TP, Type);
					}
					return true;

				case ParameterType.Number:
					return TryEncodeNumber(Text, Format, out Value);

				default:
					return false;
			}
		}

		/// <summary>
		/// Tries to interpret the text in a date control. Word stores the date in the control, if the text is recognized as a date. That
		/// date includes parts that are not displayed, such as the day or the century. If another program has replaced the text without
		/// replacing the stored date, the text is used, as it is what the reader of the document sees.
		/// </summary>
		/// <param name="Text">Text displayed in the control.</param>
		/// <param name="Format">Custom date format.</param>
		/// <param name="Culture">Culture of the control.</param>
		/// <param name="Type">Type of value.</param>
		/// <param name="Stored">Date stored in the control, if any.</param>
		/// <param name="Value">Date and time, if successful.</param>
		/// <returns>If the control contains a date.</returns>
		private static bool TryParse(string Text, string Format, CultureInfo Culture, ParameterType Type, DateTime? Stored, out DateTime Value)
		{
			bool Gregorian = Culture.DateTimeFormat.Calendar is GregorianCalendar;

			if (Gregorian && DateTime.TryParseExact(Text, Format, Culture, DateTimeStyles.AllowWhiteSpaces, out Value) &&
				(!Stored.HasValue || Value.ToString(Format, Culture) != Stored.Value.ToString(Format, Culture)))
			{
				return true;
			}

			if (Stored.HasValue)
			{
				Value = Stored.Value;
				return true;
			}

			// Word does not recognize all dates written with words. Parts that are not written must not be taken from the current date.

			if (Gregorian && DateTime.TryParse(Text, Culture, DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.RoundtripKind, out Value) &&
				Value.Kind != DateTimeKind.Local)
			{
				if (Type == ParameterType.Time)
					return Value.Date == DateTime.MinValue;
				else
					return Text.Contains(Value.Year.ToString("D4"));
			}

			Value = DateTime.MinValue;
			return false;
		}

		private static string Encode(DateTime Value, ParameterType Type)
		{
			switch (Type)
			{
				case ParameterType.Time:
					return Value.TimeOfDay.ToString();

				case ParameterType.DateTime:
					return XML.Encode(Value);

				default:
					return XML.Encode(Value, true);
			}
		}

		private static CultureInfo GetCulture(string Language)
		{
			if (string.IsNullOrEmpty(Language))
				return CultureInfo.CurrentCulture;

			try
			{
				return CultureInfo.GetCultureInfo(Language);
			}
			catch (CultureNotFoundException)
			{
				return CultureInfo.CurrentCulture;
			}
		}

		/// <summary>
		/// Converts a date format in Word to a custom date format in .NET. In Word, days and years can be written in upper case, and the
		/// separators are displayed as they are written.
		/// </summary>
		/// <param name="Format">Date format in Word.</param>
		/// <returns>Custom date format.</returns>
		private static string ToCustomFormat(string Format)
		{
			return differentParts.Replace(Format, (M) =>
			{
				string s = M.Value;

				switch (s[0])
				{
					case '\'':
					case '"':
						return s;

					case '/':
					case ':':
						return "\\" + s;

					case 'a':
					case 'A':
						return "tt";

					default:
						return s.ToLower();
				}
			});
		}

		private static ParameterType GetType(string Format)
		{
			Format = literalParts.Replace(Format, string.Empty);

			if (Format.IndexOfAny(timeParts) < 0)
				return ParameterType.Date;
			else if (Format.IndexOfAny(dateParts) < 0)
				return ParameterType.Time;
			else
				return ParameterType.DateTime;
		}

		/// <summary>
		/// Tries to encode a number, as displayed in Word. Word uses the separators of the computer where the document was edited.
		/// </summary>
		/// <param name="Text">Number, as displayed.</param>
		/// <param name="Format">Number format, or the empty string if not defined.</param>
		/// <param name="Value">Encoded number, if successful.</param>
		/// <returns>If the number could be interpreted with certainty, or as Word would do it on this computer.</returns>
		private static bool TryEncodeNumber(string Text, string Format, out string Value)
		{
			Match M = numbers.Match(Text);

			if (!M.Success)
			{
				Value = null;
				return false;
			}

			string Integer = M.Groups["Integer"].Value;
			string Fraction = M.Groups["Fraction"].Value;
			string Separator = M.Groups["Group"].Value;

			if ((Separator == "." || Separator == ",") && string.IsNullOrEmpty(Fraction) && Integer.IndexOf(Separator) == Integer.Length - 4)
			{
				// One separator followed by three digits: 12.500 is either 12500 or 12.5.

				int i = Format.LastIndexOfAny(separators);
				bool Decimal;

				if (i >= 0)
					Decimal = (Format[i] == Separator[0]) != (string.CompareOrdinal(Format, i + 1, "##0", 0, 3) == 0);
				else if (Separator == NumberFormatInfo.CurrentInfo.NumberDecimalSeparator)
					Decimal = true;
				else if (Separator == NumberFormatInfo.CurrentInfo.NumberGroupSeparator)
					Decimal = false;
				else
				{
					Value = null;
					return false;
				}

				if (Decimal)
				{
					Fraction = Integer.Substring(Integer.Length - 3);
					Integer = Integer.Substring(0, Integer.Length - 4);
					Separator = null;
				}
			}

			if (!string.IsNullOrEmpty(Separator))
				Integer = Integer.Replace(Separator, string.Empty);

			StringBuilder sb = new StringBuilder();
			string Sign = M.Groups["Sign"].Value;

			if (Sign == "-" || Sign == "\u2212")
				sb.Append('-');

			sb.Append(Integer);

			if (!string.IsNullOrEmpty(Fraction))
			{
				sb.Append('.');
				sb.Append(Fraction);
			}

			Value = sb.ToString();
			return true;
		}
	}
}
