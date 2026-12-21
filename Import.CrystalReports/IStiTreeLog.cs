#region Copyright (C) 2003-2025 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2025 Stimulsoft     							}
{	ALL RIGHTS RESERVED												}
{																	}
{	The entire contents of this file is protected by U.S. and		}
{	International Copyright Laws. Unauthorized reproduction,		}
{	reverse-engineering, and distribution of all or any portion of	}
{	the code contained in this file is strictly prohibited and may	}
{	result in severe civil and criminal penalties and will be		}
{	prosecuted to the maximum extent possible under the law.		}
{																	}
{	RESTRICTIONS													}
{																	}
{	THIS SOURCE CODE AND ALL RESULTING INTERMEDIATE FILES			}
{	ARE CONFIDENTIAL AND PROPRIETARY								}
{	TRADE SECRETS OF Stimulsoft										}
{																	}
{	CONSULT THE END USER LICENSE AGREEMENT FOR INFORMATION ON		}
{	ADDITIONAL RESTRICTIONS.										}
{																	}
{*******************************************************************}
*/
#endregion Copyright (C) 2003-2025 Stimulsoft

using System;

namespace Import.CrystalReports
{
    public interface IStiTreeLog
    {
        void OpenLog(string headerMessage);
        void CloseLog();
        void OpenNode(string message);
        void WriteNode(string message);
        void WriteNode(string message, object arg);
        void CloseNode();
    }

    internal sealed class StiNullTreeLog : IStiTreeLog
    {
        #region IStiTreeLog
        public void OpenLog(string headerMessage)
        {
        }

        public void CloseLog()
        {
        }

        public void OpenNode(string message)
        {
        }

        public void WriteNode(string message)
        {
        }

        public void WriteNode(string message, object arg)
        {
        }

        public void CloseNode()
        {
        }
        #endregion
    }
}
