# AD-To-Access

Export Active Directory user objects into a Microsoft Access database using VBScript.

## Description

This repository contains `adtoaccess.vbs`, a VBScript that queries Active Directory for user accounts and writes selected fields into an Access `.mdb` database table. It demonstrates how to:

- connect to Active Directory using `ADODB.Connection` and the `ADsDSOObject` provider
- execute an LDAP query to enumerate user objects
- open an Access database using the Microsoft Access ODBC driver
- delete and repopulate rows in an Access table
- copy properties such as `displayName`, `sAMAccountName`, `mail`, and account disabled status

## Requirements

- Windows with VBScript support
- Active Directory access from the machine running the script
- Microsoft Access ODBC driver installed
- A target Access database (`.mdb`) with an `ADUsers` table containing fields:
  - `DisplayName`
  - `UserID`
  - `EmailAddress`
  - `UserDisabled`

## Usage

1. Open `adtoaccess.vbs` in a text editor.
2. Update the LDAP query in the script to target your domain, for example:
   ```vbscript
   strQuery = "LDAP://DC=Corp,DC=domain,DC=com;(objectCategory=person);adsPath;subtree"
   ```
3. Update the Access database path in the script:
   ```vbscript
   strDBPath = "c:\\mydirectory\\ADUsers.mdb"
   ```
4. Save the script.
5. Run the script by double-clicking it or from a command prompt:
   ```cmd
   cscript //nologo adtoaccess.vbs
   ```

## Notes

- The script currently clears all rows from the `ADUsers` table before repopulating it.
- Adjust the LDAP filter or selected AD attributes as needed for your environment.
