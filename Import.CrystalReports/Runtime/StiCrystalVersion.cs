#region Copyright (C) 2003-2026 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2026 Stimulsoft     							}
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
#endregion Copyright (C) 2003-2026 Stimulsoft

using System;
using CrystalDecisions.CrystalReports.Engine;

namespace Import.CrystalReports
{
    internal static class StiCrystalVersion
    {
        #region Consts
        internal const int XiR2 = 11;
        internal const int Crystal2008 = 12;
        internal const int CrystalForVS = 13;
        #endregion

        #region Properties
        // Use the Engine bound in this domain. XI R2 and 2008 ship RAS with different assembly versions.
        internal static Version Loaded { get; } = typeof(ReportDocument).Assembly.GetName().Version;
        #endregion
    }
}
