# Project Overview

## What It Is
The ongoing-deployment-master project is an Excel workbook with a code base I created to track the deployment stages of individual devices for different customers. The workbook was designed to function as a template that is used to create working copies that are then used before archiving at a desired time interval.

### Currently this workbook allows you to track:

* Customer Name
* Device Model Number
* Device Serial Number
* Device IMEI Number
* Associated SIM cards (organized by carrier.)
* Keyboard Base Model Number (For dock-able devices.)
* Keyboard Base Serial Number (For serialized device docks.)
* Device Serial Number & Asset ID Association
* Current Device (Storage) Location
* Date of Device Data Entry
* Signature of Data Issuer (Who entered the data on this row.)
* Device Deployment Status (What deployment stage the device is at.)
* Special Device Status (Any uncommon or special device treatment.)
* Special Device Status Comments (Why a device is getting special treatment.)
* Device Deployment Completion Quality Control
* Device Shipping Medium
* Device Shipping Date
* Device Shipping Tracking Number

## How it Works
The workbook has six worksheets; Master, Special Status, Completed, Shipped, Serial Asset, and SETTINGS:

### Master:
The _Master_ worksheet is the centralized hub of the data, it is (ideally) the first place data is entered and the first place you'll need to look when wanting to know something about a specific device. The _Master_ worksheet requires the most data entry of all the worksheets and every other worksheet answers to it by way of its _Status_ column.

### Special Status:
Here we track devices that deviate from the forecasted deployment process in some way. This worksheet allows us to set a custom deployment status and leave notes to explain.

### Completed:
Once a device has completed its designated deployment process, the _Completed_ worksheet acts as a preliminary quality control check. A device's serial number is checked against the serial number on the box the device will be packaged in to be sure they match. Additionally the device model number associated with that serial number is pulled for further verification.

### Shipped:
Finally, once the device is ready to be shipped to the customer, it is entered on the _Shipped_ worksheet. This worksheet allows us to track what device was sent using what shipping medium and the shipping tracking number assigned to it, along with the date it was shipped.

### Serial Asset:
When a device has a unique asset ID associated with it the association is tracked here along with the date of the association.

### SETTINGS:
The _SETTINGS_ worksheet is simply a placeholder for the data validation drop down menus I use in the _Special Status_ worksheet. Having this worksheet act as a more user friendly GUI for altering the behavior of the workbook is its primary purpose.

## The Best Part - VBA Macros
The reason this workbook is helpful is the VBA macros that are used to automate many small details, and some daunting data maintenance tasks. I will try and list out all of the features this workbook contains and provide links for further reading on each below.

### Non-Workbook Specific Macro Features:

**Activate First Empty Cell on All Worksheets:**
This is fairly self explanatory, I feel; Upon opening the workbook the first empty cell on each worksheet within the workbook is activated, putting the user both at the latest data entered and in a prime position to enter new data.

**Un-Hide All Rows on Worksheets:**
Upon opening the workbook each active row is iterated over and un-hidden if it is hidden, this prevents users from overlooking hidden data and disrupting data lookups. _This is a standalone subroutine that operates on the referenced worksheet._

**Un-Hide All Columns on Worksheets:**
Upon opening the workbook each active column is iterated over and un-hidden if it is hidden, this prevents users from overlooking hidden data and disrupting data lookups. _This is a standalone subroutine that operates on the referenced worksheet._

**Shared Workbook Multiple Active Users Warning:**
Upon opening the workbook we check to see if the number of current users is greater than 1. If so we alert the user that they are not the only one modifying data within the workbook, and warn them about overwriting data another user may be working with. This subroutine gives the user the number of other users alongside the overwrite warning.

**Auto Filter Checking:**
Before closing the workbook we check each worksheet within the workbook for auto filtering. If we find a worksheet that doesn't have auto filter enabled then we enable it on the first row, as we assume that to be the header row. This ensures that users can quickly filter data to find what they need without having to enable auto filtering manually.

**Active Filter Checking:**
When called, this function will return whether or not _any_ worksheet within the workbook has an active filter applied to it. _This function is a more internal feature that assists other features._

**Commented Cell Value History:**
This subroutine creates a comment on the referenced cell containing only the cell value. Optionally a cell comment can be appended rather than overwritten in situations where it is beneficial to know the value history of that cell. _This feature is useful both for tracking history of data and more internal uses._

**Worksheet Column Lookup:**
This function searches the referenced worksheet for the given header, and if found, returns the column index of the header, when searching it can search for a whole value match, if desired. Additionally the function can display an error message to the user when it fails to find what it is looking for, if desired. This allows users to move columns (or rather column headers) around and not disrupt workbook functionality. _This function is primarily used in combination with others when looking up data, and allows our code to be more flexible when looking for specific columns._

**Date Automation and Validation:**
This subroutine either sets a row's "Date" cell to todays date or ensures that the given date is not a future date or a non-date.