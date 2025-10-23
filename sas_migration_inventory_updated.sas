/*****************************************************************************
 * SAS Viya Migration Asset Inventory Generator
 * Converts listing.txt into Excel workbook for migration planning
 *
 * Updates:
 * - Added file modified date
 * - Added file size (MB) for data files
 * - Excluded folders/directories from inventory
 * - Reordered columns to put filename near rating columns
 *****************************************************************************/

%let scanDirectory = A:\SASAppRoot;
%let listingFile = A:\SASAppRoot\s_mraso\Files\listing.txt;
%let outputFile = A:\SASAppRoot\s_mraso\Files\SAS_Migration_Inventory.xlsx;

/*** Configuration ***/
%let sasExts = .sas .egp;
%let dataExts = .csv .xlsx .xls .sas7bdat .sas7bcat;

/*** Step 0: Generate listing.txt - optional/only on dir refresh ***/

* Use PIPE to execute Windows DIR command and capture output ;
filename dirlist pipe "dir ""&scanDirectory"" /s /b";

* Read the directory listing and write to listing.txt ;
data _null_;
  infile dirlist truncover lrecl=32767;
  file "&listingFile";
  input line $char32767.;
  put line;
run;

filename dirlist clear;

%put ======================================;
%put Directory listing generated: &listingFile;
%put Scanning: &scanDirectory;
%put ======================================;

/*** Step 1: Read listing.txt and get file attributes ***/
%macro readListing;
  data rawListing;
    infile "&listingFile" truncover lrecl=32767;
    input line $char32767.;
    length fullPath $32767
           modifiedDate 8
           fileSizeBytes 8
           fileSizeMB 8
           isDirectory 8;
    format modifiedDate datetime20.;

    * Skip blank lines ;
    if strip(line) = '' then delete;

    * Extract full path from listing format ;
    fullPath = strip(line);

    * Initialize file attributes ;
    modifiedDate = .;
    fileSizeBytes = 0;
    fileSizeMB = 0;
    isDirectory = 0;

    * Get file attributes using FOPEN/FINFO ;
    fid = fopen(fullPath, 'i');
    if fid > 0 then do;
      * Check if it's a directory ;
      isDirectory = (finfo(fid, 'File Type') = 'Directory');

      * Only process files, not directories ;
      if isDirectory = 0 then do;
        * Get modified date/time ;
        modDateInfo = finfo(fid, 'Last Modified');
        if modDateInfo ne '' then do;
          modifiedDate = input(modDateInfo, anydtdtm40.);
        end;

        * Get file size in bytes ;
        fileSizeInfo = finfo(fid, 'File Size (bytes)');
        if fileSizeInfo ne '' then do;
          fileSizeBytes = input(fileSizeInfo, best32.);
          * Convert to MB ;
          fileSizeMB = round(fileSizeBytes / (1024 * 1024), 0.01);
        end;
      end;

      rc = fclose(fid);
    end;

    * Exclude directories - we only want files ;
    if isDirectory = 1 then delete;

    * Exclude paths with certain keywords ;
    exclude = 0;

    * Check each exclude keyword ;
    if index(lowcase(fullPath), '.git') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'archive') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'backup') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'bkup') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'bak') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'old') > 0 then exclude = 1;
    if index(lowcase(fullPath), 'scrap') > 0 then exclude = 0;

    * Exclude hidden folders (starting with .) ;
    if prxmatch('/\\\.[^\\]+/', fullPath) then exclude = 1;

    if exclude = 1 then delete;

    drop fid rc modDateInfo fileSizeInfo isDirectory;
  run;
%mend;

%readListing;

/*** Step 2: Parse file information ***/
data parsedFiles;
  set rawListing;
  length filename $256
         baseName $256
         extension $50
         rootFolder $100
         parentFolder $256
         fileType $20
         modDateFormatted $20;
  format modifiedDate datetime20.;

  * Format modified date as a readable string for Excel ;
  if modifiedDate ne . then do;
    modDateFormatted = put(datepart(modifiedDate), yymmdd10.) || ' ' ||
                       put(timepart(modifiedDate), time5.);
  end;
  else do;
    modDateFormatted = '';
  end;

  * Extract filename ;
  filename = scan(fullPath, -1, '\');

  * Extract extension ;
  if index(filename, '.') > 0 then do;
    extension = lowcase(scan(filename, -1, '.'));
    extension = '.' || extension;
    baseName = substr(filename, 1, length(filename) - length(extension));
  end;
  else do;
    extension = '';
    baseName = filename;
  end;

  * Determine file type ;
  fileType = '';
  if index("&sasExts", strip(extension)) > 0 then fileType = 'SAS Code';
  else if index("&dataExts", strip(extension)) > 0 then fileType = 'Data File';
  else fileType = 'Other';

  isSasCode = (fileType = 'SAS Code');
  isDataFile = (fileType = 'Data File');

  * Extract root folder (first folder after SASAppRoot) ;
  if index(fullPath, 'SASAppRoot\') > 0 then do;
    * Get path without filename ;
    folderPath = substr(fullPath, 1, length(fullPath) - length(filename) - 1);
    relativePath = substr(folderPath, index(folderPath, 'SASAppRoot\') + 11);

    rootFolder = scan(relativePath, 1, '\');

    * Build parentFolder with up to 3 levels (excluding filename) ;
    folder1 = scan(relativePath, 1, '\');
    folder2 = scan(relativePath, 2, '\');
    folder3 = scan(relativePath, 3, '\');

    * Only include non-empty folder levels ;
    if folder3 ne '' then
      parentFolder = catx(' / ', folder1, folder2, folder3);
    else if folder2 ne '' then
      parentFolder = catx(' / ', folder1, folder2);
    else
      parentFolder = folder1;
  end;
  else do;
    rootFolder = 'Unknown';
    parentFolder = 'Unknown';
  end;

  * Folder priority for duplicate detection ;
  select (rootFolder);
    when ('Prod') folderPriority = 1;
    when ('Shared') folderPriority = 2;
    when ('s_rashmore', 's_vwheway', 's_easpinall', 's_rontran',
          's_asundaramoorthy', 's_bverma', 's_rchen', 's_mraso')
          folderPriority = 3;
    when ('s_rgomes', 's_bcrooks', 's_hraharimanana')
          folderPriority = 4;
    otherwise folderPriority = 5;
  end;

  keep fullPath filename baseName extension rootFolder parentFolder
       fileType isSasCode isDataFile folderPriority
       modifiedDate modDateFormatted fileSizeBytes fileSizeMB;
run;

/*** Step 3: Detect duplicates ***/
proc sort data=parsedFiles;
  by baseName folderPriority;
run;

data filesWithDupes;
  set parsedFiles;
  by baseName;

  length isDuplicate $3;

  * Count duplicates by baseName ;
  if first.baseName then dupeCount = 0;
  dupeCount + 1;

  * Mark as duplicate if multiple exist ;
  if last.baseName then do;
    if dupeCount > 1 then isDuplicate = 'Yes';
    else isDuplicate = 'No';
  end;

  retain dupeCount;

  * Output with duplicate flag ;
  if last.baseName then output;
run;

* Merge duplicate flag back to all records using native SAS ;
proc sort data=parsedFiles;
  by baseName;
run;

proc sort data=filesWithDupes;
  by baseName;
run;

data filesFinal;
  merge parsedFiles(in=a)
        filesWithDupes(keep=baseName isDuplicate);
  by baseName;
  if a;

  length fileExtension $50
         migrationRating $50
         rating1 rating2 rating3 rating4 rating5 $10
         averageRating 8
         notes $500;

  fileExtension = extension;
  migrationRating = '';
  rating1 = '';
  rating2 = '';
  rating3 = '';
  rating4 = '';
  rating5 = '';
  averageRating = .;
  notes = '';
run;

/*** Step 4: Create summary statistics ***/
proc sql noprint;
  select count(*) into :totalFiles from filesFinal;
  select count(*) into :totalSas from filesFinal where isSasCode = 1;
  select count(*) into :totalData from filesFinal where isDataFile = 1;
  select count(*) into :totalDupes from filesFinal where isDuplicate = 'Yes';
quit;

* Folder counts ;
proc freq data=filesFinal noprint;
  tables rootFolder / out=folderCounts;
run;

proc sort data=folderCounts;
  by descending count;
run;

/*** Step 5: Prepare Excel workbook datasets ***/

* Summary tab ;
data summaryTab;
  length metric $50 value 8;
  metric = 'Total SAS Code Files'; value = &totalSas; output;
  metric = 'Total Data Files'; value = &totalData; output;
  metric = 'Total Files with Duplicates'; value = &totalDupes; output;
  metric = ''; value = .; output;
  metric = 'Files by Folder'; value = .; output;
run;

data summaryWithFolders;
  set summaryTab
      folderCounts(rename=(rootFolder=metric count=value));
run;

* Duplicates tab - only files with duplicates ;
data duplicatesTab;
  set filesFinal;
  where isDuplicate = 'Yes';
run;

proc sort data=duplicatesTab;
  by baseName folderPriority;
run;

* Get list of root folders for creating tabs ;
proc sql noprint;
  select distinct rootFolder into :folders separated by '|'
  from filesFinal
  order by rootFolder;
quit;

* Data files tab ;
data dataFilesTab;
  set filesFinal;
  where isDataFile = 1;
run;

proc sort data=dataFilesTab;
  by rootFolder filename;
run;

/*** Step 6: Export to Excel ***/

* Open ODS EXCEL once and keep it open ;
ods excel file="&outputFile"
  options(sheet_interval='proc' frozen_headers='yes');

* Summary tab ;
ods excel options(sheet_name='Summary' autofilter='no');
proc print data=summaryWithFolders noobs label;
  var metric value;
  label metric='Metric'
        value='Count';
run;

* Duplicates tab - reordered columns with filename near ratings ;
ods excel options(sheet_name='Duplicates' autofilter='yes');
proc print data=duplicatesTab noobs label;
  var filename parentFolder fileExtension modDateFormatted fileSizeMB
      fullPath fileType isDuplicate
      rating1 rating2 rating3 rating4 rating5 notes;
  label filename='Filename'
        parentFolder='Parent Folder'
        fileExtension='Extension'
        modDateFormatted='Modified Date'
        fileSizeMB='Size (MB)'
        fullPath='Full Path'
        fileType='File Type'
        isDuplicate='Is Duplicate'
        rating1='Rating 1'
        rating2='Rating 2'
        rating3='Rating 3'
        rating4='Rating 4'
        rating5='Rating 5'
        notes='Notes';
run;

* Individual folder tabs ;
%macro createFolderTabs;
  %let i = 1;
  %let folder = %scan(&folders, &i, |);

  %do %while(&folder ne );
    * Skip former team members ;
    %if &folder ne s_rgomes and &folder ne s_bcrooks
        and &folder ne s_hraharimanana %then %do;

      data _tempFolder;
        set filesFinal;
        where rootFolder = "&folder";
      run;

      proc sort data=_tempFolder;
        by filename;
      run;

      * Determine sheet name - truncate if needed ;
      %let sheetName = &folder;
      %if %length(&folder) > 31 %then
        %let sheetName = %substr(&folder, 1, 31);

      * Use collaborative columns for Prod and Shared ;
      %if &folder = Prod or &folder = Shared %then %do;
        ods excel options(sheet_name="&sheetName" autofilter='yes');
        proc print data=_tempFolder noobs label;
          var filename parentFolder fileExtension modDateFormatted fileSizeMB
              fullPath fileType isDuplicate
              rating1 rating2 rating3 rating4 rating5 notes;
          label filename='Filename'
                parentFolder='Parent Folder'
                fileExtension='Extension'
                modDateFormatted='Modified Date'
                fileSizeMB='Size (MB)'
                fullPath='Full Path'
                fileType='File Type'
                isDuplicate='Is Duplicate'
                rating1='Rating 1'
                rating2='Rating 2'
                rating3='Rating 3'
                rating4='Rating 4'
                rating5='Rating 5'
                notes='Notes';
        run;
      %end;
      %else %do;
        ods excel options(sheet_name="&sheetName" autofilter='yes');
        proc print data=_tempFolder noobs label;
          var filename parentFolder fileExtension modDateFormatted fileSizeMB
              fullPath fileType isDuplicate
              migrationRating notes;
          label filename='Filename'
                parentFolder='Parent Folder'
                fileExtension='Extension'
                modDateFormatted='Modified Date'
                fileSizeMB='Size (MB)'
                fullPath='Full Path'
                fileType='File Type'
                isDuplicate='Is Duplicate'
                migrationRating='Migration Rating (0-3)'
                notes='Notes';
        run;
      %end;
    %end;

    %let i = %eval(&i + 1);
    %let folder = %scan(&folders, &i, |);
  %end;
%mend;

%createFolderTabs;

* Data Files tab - with filename first and size in MB ;
ods excel options(sheet_name='Data Files' autofilter='yes');
proc print data=dataFilesTab noobs label;
  var filename parentFolder fileExtension modDateFormatted fileSizeMB
      fullPath fileType isDuplicate
      migrationRating notes;
  label filename='Filename'
        parentFolder='Parent Folder'
        fileExtension='Extension'
        modDateFormatted='Modified Date'
        fileSizeMB='Size (MB)'
        fullPath='Full Path'
        fileType='File Type'
        isDuplicate='Is Duplicate'
        migrationRating='Migration Rating (0-3)'
        notes='Notes';
run;

* Close ODS EXCEL once at the very end ;
ods excel close;

/*** Print summary to log ***/
%put ======================================;
%put Excel workbook created: &outputFile;
%put Total files: &totalFiles;
%put    - SAS Code: &totalSas;
%put    - Data Files: &totalData;
%put    - Duplicates: &totalDupes;
%put ======================================;
