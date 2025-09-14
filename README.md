# utl-r-open-closed-excel-workbook-an-update-master-sheet-using-transaction-sheet
R open closed excel workbook an update master sheet using transaction sheet
    %let pgm=utl-r-open-closed-excel-workbook-an-update-master-sheet-using-transaction-sheet;

    %stop_submission;

    R open closed excel workbook an update master sheet using transaction sheet

    Problem ( Add dinner sheet costs to breakfast and lunch master sheet )

    github
    https://tinyurl.com/3mf9w28z
    https://github.com/rogerjdeangelis/utl-r-open-closed-excel-workbook-an-update-master-sheet-using-transaction-sheet

    communities.sas
    https://tinyurl.com/ye26bys5
    https://communities.sas.com/t5/SAS-Programming/Update-Excel-Sheet/m-p/727147#M226091



              INPUT d:/xls/sheets.xlsx                 OUTPUT d:/xls/sheets.xlsx
              ======================-==                                       ADDED
      -------------------  -----------------------     -------------------------------
        |DAY    |DINNER |  1 |DAY|BREAKFAST|LUNCH|     1 |DAY|BREAKFAST|LUNCH|DINNER |
      --+-------+-------+  --+-_-+ ---------+----+     --+-_-+ ---------+----+-------+
      2 |Mon    |23     |  2 |Mon| 13.00    |17  |     2 |Mon| 13.00    |17  |23     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      3 |Tue    |27     |  3 |Tue| 18.00    |12  |     3 |Tue| 18.00    |12  |27     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      4 |Wed    |28     |  4 |Wed| 11.00    |17  |     4 |Wed| 11.00    |17  |28     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      5 |Thu    |22     |  5 |Thu| 10.00    |17  |     5 |Thu| 10.00    |17  |22     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      6 |Fri    |21     |  6 |Fri| 17.00    |17  |     6 |Fri| 17.00    |17  |21     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      7 |Sat    |27     |  7 |Sat| 14.00    |11  |     7 |Sat| 14.00    |11  |27     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      8 |Sun    |20     |  8 |Sun| 11.00    |13  |     8 |Sun| 11.00    |13  |20     |
      --+-------+-------+  --+---+ ---------+----+     --+---+ ---------+----+-------+
      [DINNER]             [MASTER]                    [MASTER]


    Related repos on end


    /**************************************************************************************************************************/
    /* INPUT                                           |  PROCESS                      |   OUTPUT (DINNER COLUMN ADDED)       */
    /*                                                 |                               | d:/xls/sheets.xlsx                   */
    /* D;/xls/sheets.xlsx (two sheets)                 | %utl_rbeginx;                 | -------------------------------      */
    /*                                                 | parmcards4;                   | 1 |DAY|BREAKFAST|LUNCH|DINNER |      */
    /* -------------------  -----------------------    | library(openxlsx)             | --+-_-+ ---------+----+-------+      */
    /*   |DAY    |DINNER |  1 |DAY|BREAKFAST|LUNCH|    | library(sqldf)                | 2 |Mon| 13.00    |17  |23     |      */
    /* --+-------+-------+  --+-_-+ ---------+----+    | source("c:/oto/fn_tosas9x.R") | --+---+ ---------+----+-------+      */
    /* 2 |Mon    |23     |  2 |Mon| 13.00    |17  |    |  wb<-loadWorkbook(            | 3 |Tue| 18.00    |12  |27     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |  "d:/xls/sheets.xlsx")        | --+---+ ---------+----+-------+      */
    /* 3 |Tue    |27     |  3 |Tue| 18.00    |12  |    |  trans <- readWorkbook(       | 4 |Wed| 11.00    |17  |28     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |     wb                        | --+---+ ---------+----+-------+      */
    /* 4 |Wed    |28     |  4 |Wed| 11.00    |17  |    |   ,sheet="transaction")       | 5 |Thu| 10.00    |17  |22     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |  getcol<-sqldf('              | --+---+ ---------+----+-------+      */
    /* 5 |Thu    |22     |  5 |Thu| 10.00    |17  |    |      select                   | 6 |Fri| 17.00    |17  |21     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |        dinner                 | --+---+ ---------+----+-------+      */
    /* 6 |Fri    |21     |  6 |Fri| 17.00    |17  |    |     from                      | 7 |Sat| 14.00    |11  |27     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |       trans')                 | --+---+ ---------+----+-------+      */
    /* 7 |Sat    |27     |  7 |Sat| 14.00    |11  |    |  writeData(wb                 | 8 |Sun| 11.00    |13  |20     |      */
    /* --+-------+-------+  --+---+ ---------+----+    |     ,sheet="master"           | --+---+ ---------+----+-------+      */
    /* 8 |Sun    |20     |  8 |Sun| 11.00    |13  |    |     ,x=getcol                 | [MASTER]                             */
    /* --+-------+-------+  --+---+ ---------+----+    |     ,startRow=1               |                                      */
    /* [SHEET1]             [MASTER]                   |     ,startCol=5               |                                      */
    /*                                                 |     ,colNames=TRUE)           |                                      */
    /*                                                 |  saveWorkbook(                |                                      */
    /* options                                         |      wb                       |                                      */
    /*  validvarname=upcase;                           |     ,"d:/xls/sheets.xlsx"     |                                      */
    /* data transaction;                               |     ,overwrite=TRUE)          |                                      */
    /*   input Day$ Dinner;                            | ;;;;                          |                                      */
    /* cards4;                                         | %utl_rendx;                   |                                      */
    /* Mon 23                                          |                               |                                      */
    /* Tue 27                                          |                               |                                      */
    /* Wed 28                                          |                               |                                      */
    /* Thu 22                                          |                               |                                      */
    /* Fri 21                                          |                               |                                      */
    /* Sat 27                                          |                               |                                      */
    /* Sun 20                                          |                               |                                      */
    /* ;;;;                                            |                               |                                      */
    /* run;quit;                                       |                               |                                      */
    /*                                                 |                               |                                      */
    /*                                                 |                               |                                      */
    /* data master;                                    |                               |                                      */
    /*   input day$ breakfast lunch;                   |                               |                                      */
    /* cards4;                                         |                               |                                      */
    /* Mon 13.00 17                                    |                               |                                      */
    /* Tue 18.00 12                                    |                               |                                      */
    /* Wed 11.00 17                                    |                               |                                      */
    /* Thu 10.00 17                                    |                               |                                      */
    /* Fri 17.00 17                                    |                               |                                      */
    /* Sat 14.00 11                                    |                               |                                      */
    /* Sun 11.00 13                                    |                               |                                      */
    /* ;;;;                                            |                               |                                      */
    /* run;quit;                                       |                               |                                      */
    /*                                                 |                               |                                      */
    /* %utlfkil(d:/xls/sheets.xlsx);                   |                               |                                      */
    /*                                                 |                               |                                      */
    /* ods excel                                       |                               |                                      */
    /*   file="d:/xls/sheets.xlsx"                     |                               |                                      */
    /*   options(sheet_name="master") ;                |                               |                                      */
    /* proc print data=master;                         |                               |                                      */
    /* run;quit;                                       |                               |                                      */
    /*                                                 |                               |                                      */
    /* ods excel options(sheet_name                    |                               |                                      */
    /*  ="transaction") ;                              |                               |                                      */
    /* proc print data=transaction;                    |                               |                                      */
    /* run;quit;                                       |                               |                                      */
    /* ods excel close;                                |                               |                                      */
    /**************************************************************************************************************************/

    /*                   _
    (_)_ __  _ __  _   _| |_
    | | `_ \| `_ \| | | | __|
    | | | | | |_) | |_| | |_
    |_|_| |_| .__/ \__,_|\__|
            |_|
    */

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

    %utlfkil(d:/xls/sheets.xlsx);

    ods excel
      file="d:/xls/sheets.xlsx"
      options(sheet_name="master")
    ;
    proc print data=master noobs;
    run;quit;

    ods excel options(sheet_name
     ="transaction") ;
    proc print data=transaction noobs;
    run;quit;
    ods excel close;

    /*
     _ __  _ __ ___   ___ ___  ___ ___
    | `_ \| `__/ _ \ / __/ _ \/ __/ __|
    | |_) | | | (_) | (_|  __/\__ \__ \
    | .__/|_|  \___/ \___\___||___/___/
    |_|
    */

    %utl_rbeginx;
    parmcards4;
    library(openxlsx)
    library(sqldf)
    source("c:/oto/fn_tosas9x.R")
     wb<-loadWorkbook(
     "d:/xls/sheets.xlsx")
     trans <- readWorkbook(
        wb
      ,sheet="transaction")
     getcol<-sqldf('
         select
           dinner
        from
          trans')
     writeData(wb
        ,sheet="master"
        ,x=getcol
        ,startRow=1
        ,startCol=4
        ,colNames=TRUE)
     saveWorkbook(
         wb
        ,"d:/xls/sheets.xlsx"
        ,overwrite=TRUE)
    ;;;;
    %utl_rendx;

    /**************************************************************************************************************************/
    /*  d:/xls/sheets.xlsx                                                                                                    */
    /*  -------------------------------                                                                                       */
    /*  1 |DAY|BREAKFAST|LUNCH|DINNER |                                                                                       */
    /*  --+-_-+ ---------+----+-------+                                                                                       */
    /*  2 |Mon| 13.00    |17  |23     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  3 |Tue| 18.00    |12  |27     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  4 |Wed| 11.00    |17  |28     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  5 |Thu| 10.00    |17  |22     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  6 |Fri| 17.00    |17  |21     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  7 |Sat| 14.00    |11  |27     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  8 |Sun| 11.00    |13  |20     |                                                                                       */
    /*  --+---+ ---------+----+-------+                                                                                       */
    /*  [MASTER]                                                                                                              */
    /**************************************************************************************************************************/

    /*        _       _           _
     _ __ ___| | __ _| |_ ___  __| |  _ __ ___ _ __   ___  ___
    | `__/ _ \ |/ _` | __/ _ \/ _` | | `__/ _ \ `_ \ / _ \/ __|
    | | |  __/ | (_| | ||  __/ (_| | | | |  __/ |_) | (_) \__ \
    |_|  \___|_|\__,_|\__\___|\__,_| |_|  \___| .__/ \___/|___/
                                              |_|
    */
    REPO
    ------------------------------------------------------------------------------------------------------------------------------------
    https://github.com/rogerjdeangelis/utl-in-palce-updates-to-an-existing-shared-excel-workbook
    https://github.com/rogerjdeangelis/utl-ods-excel-update-excel-sheet-in-place-python
    https://github.com/rogerjdeangelis/utl-update-a-master-sheet-with-transaction-sheet-using-excel-and-r-openxls-package-and-sqldf
    https://github.com/rogerjdeangelis/utl-update-an-excel-workbook-in-place
    https://github.com/rogerjdeangelis/utl-update-an-existing-excel-named-range-R-python-sas
    https://github.com/rogerjdeangelis/utl-update-existing-excel-sheet-in-place-using-r-dcom-client
    https://github.com/rogerjdeangelis/utl-update-in-place-sheet2-by-adding-dinner-costs-from-sheet1-preserving-excel-formatting-r
    https://github.com/rogerjdeangelis/utl_excel_create_sql_insert_and_value_statements_to_update_databases
    https://github.com/rogerjdeangelis/utl_excel_update_inplace
    https://github.com/rogerjdeangelis/utl_excel_update_rectangle
    https://github.com/rogerjdeangelis/utl_excel_update_xlsm_workbook_using_SAS_dataset

    /*              _
      ___ _ __   __| |
     / _ \ `_ \ / _` |
    |  __/ | | | (_| |
     \___|_| |_|\__,_|

    */
