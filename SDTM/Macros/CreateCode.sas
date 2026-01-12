
%MACRO CreateCode(DOMAIN=, ADDVARS=, CODEDATA=, SASCODE=, KEYVAR=USUBJID);

*Modify RULE/COMMENT to SAS code;
data code;
set &CODEDATA.;

* actual source variables to macro variables used in rule;
if scan(SOURCEVAR,3) ne "" then call symput(compress(VARNAME||'3'),scan(SOURCEVAR,3));
if scan(SOURCEVAR,2) ne "" then call symput(compress(VARNAME||'2'),scan(SOURCEVAR,2));
if scan(SOURCEVAR,2) ne "" then call symput(compress(VARNAME||'1'),scan(SOURCEVAR,1));
else if scan(SOURCEVAR,1) ne "" then call symput(VARNAME,scan(SOURCEVAR,1)); *if only one variable given;

* Modify rule to code;
RULE1 = resolve(RULE); *replace macrovariabls;
if 1 le index(RULE1,'=') le 3 then RULE2= VARNAME||RULE1; *Add target variable;

if RULE1 ne "" then CODE = trim(RULE1) || ';';
if RULE2 ne "" then CODE = trim(RULE2) || ';';

if COMMENT ne "" then do;
	if CODE eq "" then COM='* '||trim(VARNAME)||' '||trim(COMMENT)||';';
	else COM='* '||trim(COMMENT)||';';
end;

put code;
drop rule1 rule2;
run;


*Create SAS program;

proc SQL noprint;
	select count(distinct sourcedd) into :sourcecount from  CODE where sourcedd notin ("DERIVED","ALL","");
	select distinct sourcedd into :sourcedata separated by ',' from CODE where sourcedd notin ("DERIVED","ALL","");
quit;

filename sasfile_ "&MNTROOT/code/SDTM/Programs/&SASCODE." ;
filename sasfile "&MNTROOT/code/SDTM/Programs/&SASCODE." mod;
filename preproc "&MNTROOT/code/SDTM/Programs/PreProc_&DOMAIN..sas" mod;
filename postproc "&MNTROOT/code/SDTM/Programs/PostProc_&DOMAIN..sas" mod;

data _NULL_;
	file sasfile_;
* Header info;
	put '/***************************************************************************';
	put "STUDY    : &STUDY.";
	put "PURPOSE  : Create &DOMAIN. domain";
	put "AUTHOR   :&_CLIENTUSERNAME.";
	put "DATE     : &SYSDATE.";
	put '****************************************************************************/';
	put ;
	put '/***************************************************************************';
	put '                        Step 1 Setup                                        ';
	put '****************************************************************************/';
	put ;
run;

* Addd preprocessing code;
%IF %SYSFUNC(FEXIST(preproc)) %THEN %DO; 
	data _NULL_;
	 file sasfile;
	 *infile preproc;
	 *input line $;
	 *put _INFILE_;
	put "***             Study specific derivation for &DOMAIN. domain            ***;";
	put ;
	put 'FILENAME PREPROC "' "&MNTROOT" '/code/SDTM/Programs/PreProc_&DOMAIN..sas"; *Preproc code;';
	put '%INCLUDE PREPROC;';
	run;
%END;
%ELSE %DO; 
filename preproc "&MNTROOT/code/SDTM/Programs/PreProc_&DOMAIN..sas" mod;
data _NULL_;
	file preproc;
	put '/***************************************************************************';
	put "             Study specific derivation for &DOMAIN. domain                  ";
	put '****************************************************************************/';
run;
%END;

* Create standard code;
data _NULL_;
	file sasfile;
	put ;
	put '/***************************************************************************';
	put '                        Step 2 Get data                                     ';
	put '****************************************************************************/';
run;

%LET mergedata =;
%do source=1 %to &sourcecount.;

	%let ds=%scan("&SOURCEDATA.",&source.,",");
		%if %index(&ds.,.) %THEN %LET data=&ds.;
		%else %let data=derived.&ds.;
		%let wdata=w_%scan(&data.,2);

	%let mergedata=&mergedata. &wdata.;

proc SQL noprint;
	select distinct VARNAME into :VARS separated by ' ' from CODE where sourcedd="&DS.";
quit;

	data _NULL_;
	file sasfile;
		%if &source. = 1 %then %do;
			set CODE(where=(sourcedd in ("&DS.",""))) end=last; 		* No sourcedata;
		%end;
		%else %do;
			set CODE(where=(sourcedd="&DS.")) end=last;
		%end;
	* Header;
		if _N_=1 then do;
			put ;
			put "* Step 2.&SOURCE. Information from &DATA. ;";
			put "data &WDATA.;";
			put "set &DATA.;"; 
			put ;
		end;

		* Code;
		if _N_ ge 1 then do;
			put '   ' code com ;
		end;

		* Footer;
		if last then do;
			put ;
			put "keep USUBJID &VARS.;";
			put 'proc sort nodup;';
			put 'by USUBJID;';
			put 'run;';
  	 %let vname1=;      
			put	"proc sql noprint;";
     		put	"select catx(' ',name,'char(200)') into :vname1 separated by ','"; 
  			put "from dictionary.columns"; 
  			put	"where upcase(libname)='WORK' and upcase(memname)=upcase('&WDATA.') and type='char';";
			put	"alter table &WDATA.";
			put	"modify %NRSTR(&)vname1 ;";
			put	"quit;";
			put ;
		end;
	run;

%end;
%LET &DOMAIN._VARS1= ; %LET &DOMAIN._VARS2= ;

proc SQL noprint;
	select distinct VARIABLE into :&DOMAIN._VARS1 separated by ' ' from METAREP.SDTM_VARS(where = (. lt order lt 29 and domain="&DOMAIN."));
	select distinct VARIABLE into :&DOMAIN._VARS2 separated by ' ' from METAREP.SDTM_VARS(where = (order ge 29 and domain="&DOMAIN."));
quit;

data _NULL_;
	file sasfile;
		set CODE(where=(sourcedd="DERIVED")) end=last;

	* Header;
	if _N_=1 then do;
	 %let vname=; 
		put ;
		put '/***************************************************************************';
		put '             Step 3 Combine data and derive common variables                ';
		put '****************************************************************************/';
		put ;
		put	"data meta_&domain;";
  		put	"set METAREPT.&DOMAIN.;";
		put	"run;";
       
		put	"proc sql noprint;";
     	put	"select catx(' ',name,'char(200)') into :vname separated by ','"; 
  		put "from dictionary.columns"; 
  		put	"where libname='METAREPT' and memname='&DOMAIN' and type='char';";
		put	"alter table meta_&domain";
		put	"modify %NRSTR(&)vname ;";
		put	"quit;";

		put "data &DOMAIN._merged;";
		put "merge meta_&domain. &MERGEDATA." ';';
		put 'where USUBJID ne "";';
		put "by USUBJID;";
		put 'run;';
		put ;
		put "data &DOMAIN.;";
		put "set &DOMAIN._merged;";
		put 'where DOMAIN ne "";';
	end;

	* Code;
	if _N_ ge 1 then do;
		put '   ' code com ;
	end;

	* Footer;
	if last then do;
		put ;
		put 'proc sort nodup;';
		put "by &KEYVAR.;";
		put 'run;';
		put ;
		put "data SDTM.&DOMAIN.;";
		put "set &DOMAIN.;";
		put "by &KEYVAR.;";
		put "retain SEQ;";
		put 'if first.USUBJID then SEQ = 1;';
		put 'else SEQ + 1;';
		put "&DOMAIN.SEQ = SEQ;";
		put "keep &&&DOMAIN._VARS1.";
		put "     &&&DOMAIN._VARS2.";
		put "     &ADDVARS.;";
		put 'run;';
		put ;
	end;
run;

* Addd postprocessing code;
	data _NULL_;
	 file sasfile;
		put ;
		put "***          Study specific derivation for SUPP&DOMAIN. domain           ***;";
		put ;
		put 'FILENAME POSTPROC "' "&MNTROOT" '/code/SDTM/Programs/PostProc_&DOMAIN..sas"; *postproc code;';
		put '%INCLUDE POSTPROC;';
	run;

%IF %SYSFUNC(FEXIST(postproc)) EQ 0 %THEN %DO; 
filename postproc "&MNTROOT/code/SDTM/Programs/PostProc_&DOMAIN..sas" mod;
data _NULL_;
	file postproc;
		put ;
		put "***          Study specific derivation for SUPP&DOMAIN. domain           ***;";
		put ;
		put '***                            ADD CODE HERE                                  ***;';
		put ;
	put ;
run;
%END;


%MEND CreateCode;
