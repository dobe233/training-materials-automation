using System;

namespace ExcelTemplateAutomationTool.Core.Exceptions
{
    public sealed class ExcelEngineException : Exception
    {
        public ExcelEngineException(string message, Exception innerException)
            : base(message, innerException)
        {
        }
    }
}
