using System.Globalization;
using System.Windows;
using System.Windows.Data;

namespace NovaOffice.Writer.Views;

public sealed class DoubleToGridLength : IValueConverter
{
    public static readonly DoubleToGridLength Instance = new();

    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        new GridLength(value is double d && d > 0 ? d : 0);

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is GridLength g ? g.Value : 0d;
}

/// <summary>Visible si el número es mayor que cero (o al revés con el parámetro "invert").</summary>
public sealed class CountToVisibility : IValueConverter
{
    public static readonly CountToVisibility Instance = new();

    public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
    {
        var visible = value is int n && n > 0;
        if (parameter as string == "invert") visible = !visible;
        return visible ? Visibility.Visible : Visibility.Collapsed;
    }

    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
        throw new NotSupportedException();
}
