using System;
using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface ISignInWorkbookReader
    {
        SignInSourceData Read(string path);
    }

    public interface ICourseScheduleReader
    {
        CourseScheduleData Read(string path);
    }

    public interface IDutyRosterReader
    {
        IList<DutyAssignment> Read(string path);
    }

    public interface IWordEngine : IDisposable
    {
        ManualGenerationResult Generate(ManualGenerationRequest request);
        void Close();
    }
}
