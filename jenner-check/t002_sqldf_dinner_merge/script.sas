/* Adapted from utl-r-open-closed-excel-workbook-an-update-master-sheet-using-transaction-sheet.sas
   The repo's R block reads the "transaction" and "master" sheets back out of the
   workbook via openxlsx::readWorkbook(), pulls the dinner column with
   sqldf('select dinner from trans'), and writes it into the master sheet with
   writeData(). Jenner doesn't run external R (library(openxlsx)/sqldf, and the
   hardcoded source("c:/oto/fn_tosas9x.R")), so this bundle is a native-SAS caller
   exercising the same transaction/master merge the R block performs, using
   PROC SQL against the same two DATA steps from the master file. */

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

/* SAS-native counterpart of the R block's
   getcol <- sqldf('select dinner from trans')
   writeData(wb, sheet="master", x=getcol, startCol=4, ...) */
proc sql;
  create table master_updated as
  select m.day, m.breakfast, m.lunch, t.dinner
  from master m
  left join transaction t
  on m.day = t.day;
quit;

proc print data=master_updated noobs;
run;
