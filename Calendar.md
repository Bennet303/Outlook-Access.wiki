# Calendar Class
Contains functions to read and write in an Outlook-Calendar.
## General
**Namespace:** Outlook_Access

## Constructors
By creating a Calender Object, you automatically connect an logon to Outlook. You can choose between the following constructors:

### Parameters
If a parameter is not handed over in the constructor call, it's standard value is used.
* ```cs string pUsername```:

 represents the Outlook-Username/Email-adress (**standard:** Missing.Value)
* `string pPassword`:

 represents the Outlook password (**standard:** Missing.Value) 
(**Not recommended to use** and not even needed in most of the cases)
* `bool pShowDialog` - **True** to display the MAPI logon dialog box to allow the user to select a MAPI profile (**standard:** False)
* `bool pNewSession` - **True** to create a new Outlook session (**standard:** True)


`public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession, string pNamespace, string pFolderID)`

`public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession, string pFolderID)`

`public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession)`

`public Calendar(string pUsername, string pPassword)`

`public Calendar(string pFolderID)`

`public Calendar()`


