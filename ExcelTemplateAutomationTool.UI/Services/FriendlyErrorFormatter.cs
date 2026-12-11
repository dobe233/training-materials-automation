using System;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public static class FriendlyErrorFormatter
    {
        public static string Format(Exception exception)
        {
            return Format(exception == null ? null : exception.Message);
        }

        public static string Format(string message)
        {
            var value = (message ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(value)) return "发生未知错误，请打开日志查看详细信息。";
            if (Contains(value, "80070520") || Contains(value, "登录会话不存在"))
                return "当前 Windows 登录会话无法启动 Office。请退出远程软件后重新连接，或在本机登录桌面后重试。";
            if (Contains(value, "未检测到 Microsoft Excel") || Contains(value, "Excel.Application") || Contains(value, "Ket.Application"))
                return "无法启动 Excel 或 WPS 表格。请确认已安装并能正常打开文件。";
            if (Contains(value, "未检测到 Microsoft Word") || Contains(value, "Word.Application") || Contains(value, "Wps.Application"))
                return "无法启动 Word 或 WPS 文字。请确认已安装并能正常打开文档。";
            if (Contains(value, "正在被另一进程使用") || Contains(value, "because it is being used"))
                return "文件正在被其他程序占用，请关闭对应的 Excel、Word、WPS 或资源管理器预览后重试。";
            if (Contains(value, "拒绝访问") || Contains(value, "Access to the path"))
                return "没有文件写入权限，请检查目标文件夹权限或关闭安全软件拦截。";
            if (Contains(value, "磁盘空间") || Contains(value, "disk full"))
                return "磁盘空间不足，清理空间后重试。";
            return value;
        }

        private static bool Contains(string value, string text)
        {
            return value.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
