Config folder

* config.json
  * * description
      * The config for job feedfile to use excel spec in data_12_05_2026 by number of job following num of excel and name of excel file is name of Job_configure name in Job_configured object list
    * structure
      * json format
        * base_path (generated) : currently path of project
        * execute(list of string) : item name of Job_configured for run script
        * Job_configured (list of object) : list of any Jobs
          * Job_configured name (list of dicts) : Name for use in execute parse
            * input_excel (String) : path of Layout excel spec start at input folder in project
            * sheet_name (string) : name of Table spec sheet
            * sheet_format (string) : name of table regex spec sheet
            * sheet_field (string) : name of column in table spec sheet to identify key value
            * input_file (string) : path of text file to validation
            * eliminator (string) : specail char of data saparation if not, use null
            * is_decoding (boolean) : readable of input_file (not in utf-8, tis-620, iso8859-11)
            * encoding (string) : Character Encoding of input_file
* config_dump.json
  * description
    * The config for job dump file to use excel spec file in input/excel/Dump folder by one excel is one job_configured item. Name of excel file is Name of job_configure item in Job_configured
  * structure
    * json format
      * base_path (generated) : currently path of project
      * execute(list of string) : item name of Job_configured for run script
      * Job_configured (list of object) : list of any Jobs
        * Job_configured name (list of dicts) : Name for use in execute parse
          * input_excel (String) : path of Layout excel spec start at input folder in project
          * sheet_name (string) : name of Table spec sheet
          * sheet_format (string) : name of table regex spec sheet
          * sheet_field (string) : name of column in table spec sheet to identify key value
          * input_file (string) : path of text file to validation
          * eliminator (string) : specail char of data saparation if not, use null
          * is_decoding (boolean) : readable of input_file (not in utf-8, tis-620, iso8859-11)
          * encoding (string) : Character Encoding of input_file

## Log

* gen date : 09062026
  * config.json : 58 jobs
  * config_dump.json : 40 jobs
    * no input_file (0 byte) : 4 jobs (Dump_Analysis_AMFCRT00, Dump_Analysis_AMLETGUA, Dump_Analysis_AMMSDU01_11, Dump_Analysis_AMTRPYMT)
