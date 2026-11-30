Script to identify Needham items that are ready to be moved from the new shelf to the regular stacks and update the location code accordingly. 

Execution Plan:
* Run query to identify Needham items with a new location, where at least one Needham item sharing that record was created more than 6 months prior.
* Record list of titles being updated to an Excel file that is emailed to designated staff
* Use Sierra API to update the location code of each item.
