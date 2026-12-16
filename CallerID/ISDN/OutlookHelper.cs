#region Copyright (C) 2005-2010 Team MediaPortal

// Copyright (C) 2005-2010 Team MediaPortal
// http://www.team-mediaportal.com
// 
// MediaPortal is free software: you can redistribute it and/or modify
// it under the terms of the GNU General Public License as published by
// the Free Software Foundation, either version 2 of the License, or
// (at your option) any later version.
// 
// MediaPortal is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
// GNU General Public License for more details.
// 
// You should have received a copy of the GNU General Public License
// along with MediaPortal. If not, see <http://www.gnu.org/licenses/>.

#endregion

using System;
using System.IO;
using MediaPortal.GUI.Library;
using MediaPortal.Util;
using Exception = System.Exception;

namespace ProcessPlugins.CallerId
{
  /// <summary>
  /// Summary description for OutlookHelper.
  /// Uses late-bound COM so the plugin does not depend on Office PIAs.
  /// </summary>
  public class OutlookHelper
  {
    public struct Caller
    {
      public string Name;
      public string Type;
      public bool HasPicture;
    }

    private static string GetString(dynamic item, string property)
    {
      try
      {
        object value = item.GetType().InvokeMember(property,
          System.Reflection.BindingFlags.GetProperty, null, item, null);
        return value == null ? null : value.ToString();
      }
      catch
      {
        return null;
      }
    }

    private static void SetType(Caller found, string value, string query, string type)
    {
      if (found.Type == null && value == query)
      {
        found.Type = type;
      }
    }

    public static Caller OutlookLookup(string outlookQuery)
    {
      Caller found = new Caller();

      try
      {
        Type outlookType = Type.GetTypeFromProgID("Outlook.Application");
        if (outlookType == null)
        {
          return found;
        }

        dynamic olApplication = Activator.CreateInstance(outlookType);
        dynamic olNamespace = olApplication.GetNamespace("mapi");
        dynamic olContacts = olNamespace.GetDefaultFolder(10); // olFolderContacts
        dynamic olItems = olContacts.Items;

        string sFilter
          = "[AssistantTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[Business2TelephoneNumber] = '" + outlookQuery + "' Or "
            + "[BusinessFaxNumber] = '" + outlookQuery + "' Or "
            + "[BusinessTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[CallbackTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[CarTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[CompanyMainTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[Home2TelephoneNumber] = '" + outlookQuery + "' Or "
            + "[HomeFaxNumber] = '" + outlookQuery + "' Or "
            + "[HomeTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[ISDNNumber] = '" + outlookQuery + "' Or "
            + "[MobileTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[OtherFaxNumber] = '" + outlookQuery + "' Or "
            + "[OtherTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[PrimaryTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[RadioTelephoneNumber] = '" + outlookQuery + "' Or "
            + "[TelexNumber] = '" + outlookQuery + "' Or "
            + "[TTYTDDTelephoneNumber] = '" + outlookQuery + "'";

        dynamic olContactItem = olItems.Find(sFilter);

        if (olContactItem != null)
        {
          SetType(found, GetString(olContactItem, "AssistantTelephoneNumber"), outlookQuery, "Assistant Telephone");
          SetType(found, GetString(olContactItem, "Business2TelephoneNumber"), outlookQuery, "Business 2 Telephone");
          SetType(found, GetString(olContactItem, "BusinessFaxNumber"), outlookQuery, "Business Fax");
          SetType(found, GetString(olContactItem, "BusinessTelephoneNumber"), outlookQuery, "Business Telephone");
          SetType(found, GetString(olContactItem, "CallbackTelephoneNumber"), outlookQuery, "Callback Telephone");
          SetType(found, GetString(olContactItem, "CarTelephoneNumber"), outlookQuery, "Car Telephone");
          SetType(found, GetString(olContactItem, "CompanyMainTelephoneNumber"), outlookQuery, "Company Main Telephone");
          SetType(found, GetString(olContactItem, "Home2TelephoneNumber"), outlookQuery, "Home 2 Telephone");
          SetType(found, GetString(olContactItem, "HomeFaxNumber"), outlookQuery, "Home Fax");
          SetType(found, GetString(olContactItem, "HomeTelephoneNumber"), outlookQuery, "Home Telephone");
          SetType(found, GetString(olContactItem, "ISDNNumber"), outlookQuery, "ISDN");
          SetType(found, GetString(olContactItem, "MobileTelephoneNumber"), outlookQuery, "Mobile Telephone");
          SetType(found, GetString(olContactItem, "OtherFaxNumber"), outlookQuery, "Other Fax");
          SetType(found, GetString(olContactItem, "OtherTelephoneNumber"), outlookQuery, "Other Telephone");
          SetType(found, GetString(olContactItem, "PrimaryTelephoneNumber"), outlookQuery, "Primary Telephone");
          SetType(found, GetString(olContactItem, "RadioTelephoneNumber"), outlookQuery, "Radio Telephone");
          SetType(found, GetString(olContactItem, "TelexNumber"), outlookQuery, "Telex");
          SetType(found, GetString(olContactItem, "TTYTDDTelephoneNumber"), outlookQuery, "TTYTDD Telephone");

          found.Name = GetString(olContactItem, "FullName");

          try
          {
            dynamic attachments = olContactItem.Attachments;
            if (attachments != null && attachments.Count > 0)
            {
              dynamic attachment = attachments[1];
              if (attachment != null)
              {
                string fileName = GetString(attachment, "FileName");
                if (!string.IsNullOrEmpty(fileName))
                {
                  Log.Debug(CallerIdPlugin.ThumbsPath + @"\" + fileName);
                  attachment.SaveAsFile(CallerIdPlugin.ThumbsPath + @"\" + fileName);
                  found.HasPicture = true;
                }
              }
            }
          }
          catch (Exception ex)
          {
            Log.Debug("Outlook attachment exception: {0}", ex.Message);
          }
        }

        olContactItem = null;
        olItems = null;
        olContacts = null;
        olNamespace = null;
        olApplication = null;
      }
      catch (Exception ex)
      {
        Log.Info("Outlook exception: {0}", ex.Message);
      }

      return found;
    }
  }
}
