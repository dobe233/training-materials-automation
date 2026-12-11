using System;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface ISeatCardConfigReader
    {
        SeatCardTemplateDefinition Read(string configPath);
    }

    public interface ISeatCardEngine : IDisposable
    {
        SeatCardGenerationResult Generate(SeatCardGenerationRequest request);

        void Close();
    }
}
