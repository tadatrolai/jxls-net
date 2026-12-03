using System;

namespace Jxls.Common
{
    public class Size : IEquatable<Size>
    {
        public static readonly Size ZeroSize = new(0, 0);

        public int Width { get; set; }
        public int Height { get; set; }

        public Size() { }

        public Size(int width, int height)
        {
            Width = width;
            Height = height;
        }

        public Size Minus(Size aSize) => new(Width - aSize.Width, Height - aSize.Height);

        public Size Add(Size aSize) => new(Width + aSize.Width, Height + aSize.Height);

        public Size Append(int width, int height)
        {
            Width += width;
            Height += height;
            return this;
        }

        public Size Append(Size aSize) => Append(aSize.Width, aSize.Height);

        public override string ToString() => $"({Width},{Height})";

        public bool Equals(Size? other)
        {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return Width == other.Width && Height == other.Height;
        }

        public override bool Equals(object? obj) => obj is Size other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                return (Width * 397) ^ Height;
            }
        }
    }
}
