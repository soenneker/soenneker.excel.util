using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Linq.Expressions;
using System.Reflection;
using Soenneker.Excel.Util.Attributes;
using Soenneker.Extensions.Type;

namespace Soenneker.Excel.Util;

internal sealed class ExcelColumn<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>
{
    internal delegate void Setter(ref T target, ReadOnlySpan<char> value, string? original);
    private delegate void Assign<TValue>(ref T target, TValue value);

    internal static readonly ExcelColumn<T>[] Columns = Array.ConvertAll(
        Array.FindAll(typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance),
            static p => p.GetMethod?.IsPublic == true && p.SetMethod?.IsPublic == true && p.GetIndexParameters().Length == 0),
        static p => new ExcelColumn<T>(p));

    internal readonly string Name;
    internal readonly Type Scalar;
    internal readonly Setter Set;
    internal readonly ActionSerial? SetSerial;
    internal delegate void ActionSerial(ref T target, double days, bool date1904);
    internal readonly Action<StreamWriter, T> Write;

    private ExcelColumn(PropertyInfo property)
    {
        Name = property.GetCustomAttribute<ExcelColumnAttribute>()?.Name ?? property.Name;
        Type type = property.PropertyType;
        Scalar = Nullable.GetUnderlyingType(type) ?? type;
        if (Scalar == typeof(DateTime))
        {
            var set = Bind<DateTime>(property);
            SetSerial = (ref T target, double days, bool date1904) => set(ref target, Date(days, date1904));
        }
        else if (Scalar == typeof(DateOnly))
        {
            var set = Bind<DateOnly>(property);
            SetSerial = (ref T target, double days, bool date1904) => set(ref target, DateOnly.FromDateTime(Date(days, date1904)));
        }
        else if (Scalar == typeof(TimeOnly))
        {
            var set = Bind<TimeOnly>(property);
            SetSerial = (ref T target, double days, bool _) => set(ref target, TimeOnly.FromDateTime(DateTime.FromOADate(days)));
        }
        else if (Scalar == typeof(TimeSpan))
        {
            var set = Bind<TimeSpan>(property);
            SetSerial = (ref T target, double days, bool _) => set(ref target, TimeSpan.FromDays(days));
        }

        var source = Expression.Parameter(typeof(T));
        var access = Expression.Property(source, property);
        if (Scalar == typeof(string))
        {
            var get = Expression.Lambda<Func<T, string?>>(access, source).Compile();
            var set = Bind<string>(property);
            Set = (ref T item, ReadOnlySpan<char> span, string? text) => set(ref item, text ?? span.ToString());
            Write = (writer, item) => WorkbookWriter.Text(writer, get(item));
        }
        else if (Scalar == typeof(bool))
        {
            var get = Getter<bool>(source, access);
            var set = Bind<bool>(property);
            Set = (ref T item, ReadOnlySpan<char> value, string? _) =>
            {
                if (value is "1" or "0")
                    set(ref item, value is "1");
                else if (bool.TryParse(value, out bool flag))
                    set(ref item, flag);
            };
            Write = (writer, item) => writer.Write(get(item) switch
            {
                true => " t=\"b\"><v>1</v></c>",
                false => " t=\"b\"><v>0</v></c>",
                null => "/>"
            });
        }
        else if (Scalar == typeof(int)) (Set, Write) = Map<int>(property, source, access, null);
        else if (Scalar == typeof(double)) (Set, Write) = Map<double>(property, source, access, null);
        else if (Scalar == typeof(decimal)) (Set, Write) = Map<decimal>(property, source, access, "");
        else if (Scalar == typeof(long)) (Set, Write) = Map<long>(property, source, access, "");
        else if (Scalar == typeof(float)) (Set, Write) = Map<float>(property, source, access, null);
        else if (Scalar == typeof(short)) (Set, Write) = Map<short>(property, source, access, null);
        else if (Scalar == typeof(byte)) (Set, Write) = Map<byte>(property, source, access, null);
        else if (Scalar == typeof(uint)) (Set, Write) = Map<uint>(property, source, access, null);
        else if (Scalar == typeof(ushort)) (Set, Write) = Map<ushort>(property, source, access, null);
        else if (Scalar == typeof(sbyte)) (Set, Write) = Map<sbyte>(property, source, access, null);
        else if (Scalar == typeof(ulong)) (Set, Write) = Map<ulong>(property, source, access, "");
        else if (Scalar == typeof(DateTime)) (Set, Write) = Map<DateTime>(property, source, access, "O");
        else if (Scalar == typeof(DateTimeOffset)) (Set, Write) = Map<DateTimeOffset>(property, source, access, "O");
        else if (Scalar == typeof(DateOnly)) (Set, Write) = Map<DateOnly>(property, source, access, "O");
        else if (Scalar == typeof(TimeOnly)) (Set, Write) = Map<TimeOnly>(property, source, access, "O");
        else if (Scalar == typeof(TimeSpan)) (Set, Write) = Map<TimeSpan>(property, source, access, "c");
        else if (Scalar == typeof(Guid)) (Set, Write) = Map<Guid>(property, source, access, "");
        else
        {
            var get = Expression.Lambda<Func<T, object?>>(Expression.Convert(access, typeof(object)), source).Compile();
            var set = Bind<object>(property);
            Set = (ref T item, ReadOnlySpan<char> span, string? text) =>
            {
                object? converted = ConvertOther(type, text ?? span.ToString());
                if (converted != null)
                    set(ref item, converted);
            };
            Write = (writer, item) => WorkbookWriter.Text(writer, Convert.ToString(get(item), CultureInfo.InvariantCulture));
        }
    }

    // Excel's 1900 calendar counts a fictitious leap day at serial 60.
    private static DateTime Date(double days, bool date1904) =>
        DateTime.FromOADate(days + (date1904 ? 1462 : days < 60 ? 1 : 0));

    [UnconditionalSuppressMessage("AOT", "IL3050", Justification = "Read and ReadRows expose the dynamic code requirement. Writing never invokes this conversion.")]
    private static object? ConvertOther(Type type, string text) => type.ConvertPropertyValue(text);

    private static Assign<TValue> Bind<TValue>(PropertyInfo property)
    {
        var target = Expression.Parameter(typeof(T).MakeByRefType());
        var value = Expression.Parameter(typeof(TValue));
        var call = Expression.Call(target, property.SetMethod!, Expression.Convert(value, property.PropertyType));
        return Expression.Lambda<Assign<TValue>>(call, target, value).Compile();
    }

    private static Func<T, TValue?> Getter<TValue>(ParameterExpression source, Expression access) where TValue : struct =>
        Expression.Lambda<Func<T, TValue?>>(Expression.Convert(access, typeof(TValue?)), source).Compile();

    // A text format preserves round-trip dates and values beyond Excel's 15 significant digits.
    private static (Setter, Action<StreamWriter, T>) Map<TValue>(PropertyInfo property, ParameterExpression source, Expression access, string? textFormat)
        where TValue : struct, ISpanFormattable, ISpanParsable<TValue>
    {
        var get = Getter<TValue>(source, access);
        var set = Bind<TValue>(property);
        return (Parse, Format);

        void Parse(ref T item, ReadOnlySpan<char> span, string? original)
        {
            if (typeof(TValue) == typeof(DateTime))
            {
                if (DateTime.TryParse(span, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime date))
                    set(ref item, (TValue)(object)date);
            }
            else if (typeof(TValue) == typeof(decimal))
            {
                if (decimal.TryParse(span, NumberStyles.Number | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out decimal amount))
                    set(ref item, (TValue)(object)amount);
            }
            else if (TValue.TryParse(span, CultureInfo.InvariantCulture, out TValue parsed))
                set(ref item, parsed);
            else if (textFormat is null or "" && typeof(TValue) != typeof(Guid) && span.ContainsAny('.', 'E', 'e') && decimal.TryParse(span, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal number)
                     && decimal.IsInteger(number))
            {
                // Some producers serialize whole numbers with a fractional part or exponent.
                Span<char> digits = stackalloc char[32];
                if (number.TryFormat(digits, out int written, "F0", CultureInfo.InvariantCulture) &&
                    TValue.TryParse(digits[..written], CultureInfo.InvariantCulture, out parsed))
                    set(ref item, parsed);
            }
        }

        void Format(StreamWriter writer, T item)
        {
            if (get(item) is not { } value)
            {
                writer.Write("/>");
                return;
            }

            Span<char> buffer = stackalloc char[64];
            if (!value.TryFormat(buffer, out int count, textFormat, CultureInfo.InvariantCulture))
                throw new FormatException("Cell value exceeds the scalar formatting buffer.");

            bool numeric = textFormat == null &&
                !(typeof(TValue) == typeof(double) && !double.IsFinite((double)(object)value)) &&
                !(typeof(TValue) == typeof(float) && !float.IsFinite((float)(object)value));
            writer.Write(numeric ? "><v>" : " t=\"inlineStr\"><is><t>");
            writer.Write(buffer[..count]);
            writer.Write(numeric ? "</v></c>" : "</t></is></c>");
        }
    }
}
