using System.Collections;
using System.Collections.Generic;

namespace Jxls.Common
{
    public class GroupData
    {
        public object? Item { get; set; }
        public ICollection<object?> Items { get; set; }

        public GroupData(object? groupItem, ICollection<object?> groupItems)
        {
            Item = groupItem;
            Items = groupItems;
        }

        public override string ToString() => $"GroupData: {(Item == null ? "null" : Item.ToString())}";
    }
}
