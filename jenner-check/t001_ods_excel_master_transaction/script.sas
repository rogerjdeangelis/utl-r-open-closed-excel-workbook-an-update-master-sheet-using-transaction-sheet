/* Adapted from utl-r-open-closed-excel-workbook-an-update-master-sheet-using-transaction-sheet.sas
   Original hardcoded path d:/xls/sheets.xlsx redirected to a relative path so the
   workbook lands alongside this bundle instead of a Windows drive letter. The DATA
   steps and PROC PRINT-into-ODS EXCEL logic are otherwise byte-identical to the
   author's pure-SAS section. */

options
 validvarname=upcase;
data transaction;
  input Day$ Dinner;
cards4;
Mon 23
Tue 27
Wed 28
Thu 22
Fri 21
Sat 27
Sun 20
;;;;
run;quit;


data master;
  input day$ breakfast lunch;
cards4;
Mon 13.00 17
Tue 18.00 12
Wed 11.00 17
Thu 10.00 17
Fri 17.00 17
Sat 14.00 11
Sun 11.00 13
;;;;
run;quit;

ods excel
  file="sheets.xlsx"
  options(sheet_name="master")
;
proc print data=master noobs;
run;quit;

ods excel options(sheet_name
 ="transaction") ;
proc print data=transaction noobs;
run;quit;
ods excel close;
