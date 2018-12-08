# Calendar Class
Contains functions to read and write in an Outlook-Calendar.
## General
**Namespace:** Outlook_Access

## Constructors
By creating a Calender Object, you automatically connect an logon to Outlook. You can choose between the following constructors:

### Parameters
If a parameter is not handed over in the constructor call, it's standard value is used.

***

`string pUsername`

 Represents the Outlook-Username/Email-adress 

(**standard (for pUsername = null):** Missing.Value)

***

`string pPassword`

 Represents the Outlook password 

(**standard (for pPassword = null):** Missing.Value) 
(**Not recommended to use** and not even needed in most of the cases)

***

`bool pShowDialog`

**True** to display the MAPI logon dialog box to allow the user to select a MAPI profile 

(**standard:** False)

***

`bool pNewSession`

**True** to create a new Outlook session 

(**standard:** True)

***

`string pNamespace`

The Outlook namespace that shall be accessed

(**standard:** "mapi")

***

`string pFolder`

The Outlook Folder in the namespace that shall be accessed

(**standard (for pFolderID = null):** Default Folder of the namespace)

### Constructor calls

```csharp
public Calendar()
```
***
```csharp
public Calendar(string pUsername)
```
***
```csharp  
public Calendar(string pUsername, string pPassword)
```
***
```csharp
public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession)
```
***
```csharp
public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession, string pFolderID)
```
***
```csharp
public Calendar(string pUsername, string pPassword, bool pShowDialog, bool pNewSession, string pNamespace, string pFolderID)
```

## Methods

### FindAppointmentsInRange()

### FindAppointmentsBySubject()

### FindAppointmentBySubjects()

### FindAppointmentsByLocation()

### FindAppointmentsByLocation()

***

### AddAppointment()

### AddRecurringAppointment()

### EditRecurringItem()




