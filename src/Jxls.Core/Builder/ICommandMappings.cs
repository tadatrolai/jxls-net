using System;

namespace Jxls.Builder
{
    public interface ICommandMappings
    {
        void AddCommandMapping(string commandName, Type commandClass);
        void RemoveCommandMapping(string commandName);
        Type? GetCommandClass(string commandName);
    }
}
