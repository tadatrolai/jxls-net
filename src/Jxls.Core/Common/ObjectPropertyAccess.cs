using System;
using System.Collections;
using System.Reflection;
using Jxls.Logging;

namespace Jxls.Common
{
    public static class ObjectPropertyAccess
    {
        public static void SetObjectProperty(object obj, string propertyName, string propertyValue, IJxlsLogger logger)
        {
            try
            {
                SetObjectProperty(obj, propertyName, propertyValue);
            }
            catch (Exception e)
            {
                logger.HandleSetObjectPropertyException(e, obj, propertyName, propertyValue);
            }
        }

        public static void SetObjectProperty(object obj, string propertyName, string propertyValue)
        {
            if (obj == null) throw new ArgumentNullException(nameof(obj));
            if (string.IsNullOrEmpty(propertyName)) throw new ArgumentNullException(nameof(propertyName));

            var type = obj.GetType();
            var prop = type.GetProperty(propertyName, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (prop != null && prop.CanWrite)
            {
                object? converted = ConvertValue(propertyValue, prop.PropertyType);
                prop.SetValue(obj, converted);
                return;
            }

            string setterName = "Set" + char.ToUpperInvariant(propertyName[0]) + propertyName.Substring(1);
            var method = type.GetMethod(setterName, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase, null, new[] { typeof(string) }, null);
            if (method != null)
            {
                method.Invoke(obj, new object[] { propertyValue });
                return;
            }

            throw new MissingMemberException(type.FullName, propertyName);
        }

        public static object? GetObjectProperty(object? obj, string propertyName, IJxlsLogger logger)
        {
            try
            {
                return GetObjectProperty(obj, propertyName);
            }
            catch (Exception e)
            {
                logger.HandleGetObjectPropertyException(e, obj!, propertyName);
                return null;
            }
        }

        public static object? GetObjectProperty(object? obj, string propertyName)
        {
            if (obj == null) return null;
            if (string.IsNullOrEmpty(propertyName)) return null;

            string[] parts = propertyName.Split('.');
            object? current = obj;
            foreach (string part in parts)
            {
                if (current == null) return null;
                current = GetSingleProperty(current, part);
            }
            return current;
        }

        private static object? GetSingleProperty(object obj, string propertyName)
        {
            if (obj is IDictionary dict)
            {
                if (dict.Contains(propertyName))
                {
                    return dict[propertyName];
                }
                foreach (DictionaryEntry entry in dict)
                {
                    if (entry.Key is string keyStr && string.Equals(keyStr, propertyName, StringComparison.OrdinalIgnoreCase))
                    {
                        return entry.Value;
                    }
                }
                return null;
            }

            var type = obj.GetType();
            var prop = type.GetProperty(propertyName, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
            if (prop != null && prop.CanRead)
            {
                return prop.GetValue(obj);
            }

            string getterName = "Get" + char.ToUpperInvariant(propertyName[0]) + propertyName.Substring(1);
            var method = type.GetMethod(getterName, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase, null, Type.EmptyTypes, null);
            if (method != null)
            {
                return method.Invoke(obj, null);
            }

            throw new MissingMemberException(type.FullName, propertyName);
        }

        private static object? ConvertValue(string value, Type targetType)
        {
            if (targetType == typeof(string)) return value;
            var underlying = Nullable.GetUnderlyingType(targetType) ?? targetType;
            if (underlying.IsEnum) return Enum.Parse(underlying, value, ignoreCase: true);
            if (underlying == typeof(bool)) return bool.Parse(value);
            if (underlying == typeof(int)) return int.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
            if (underlying == typeof(long)) return long.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
            if (underlying == typeof(double)) return double.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
            if (underlying == typeof(decimal)) return decimal.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
            return Convert.ChangeType(value, underlying, System.Globalization.CultureInfo.InvariantCulture);
        }
    }
}
