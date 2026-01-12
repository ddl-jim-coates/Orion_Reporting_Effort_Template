%MACRO CreateXPT(XDS= ,ADDVARC= ,ADDVARN= );

%LET mXDS=%upcase(&XDS.);
%IF %index(&XDS.,SUPP) gt 0 %THEN %LET mXDS=SUPPQUAL; *SUPP domain;
%LOCAL MVARLIST CVARLIST DVARLIST;

proc SQL noprint;
	select distinct VARIABLE into :MVARLIST separated by ' ' from METAREP.SDTM_VARS where DOMAIN="&mXDS." and CORE ne ""; *List of all variables;
	select count(distinct VARIABLE) into :MVARS              from METAREP.SDTM_VARS where DOMAIN="&mXDS." and CORE ne ""; *Count of all variables;
	select distinct VARIABLE into :DVARLIST separated by ' ' from METAREP.SDTM_VARS where DOMAIN="&mXDS." and CORE notin ("Req" "Exp"); *List of permitted variables;
	select distinct VARIABLE into :CVARLIST separated by ' ' from METAREP.SDTM_VARS where DOMAIN="&mXDS." and TYPE eq "Char"; *List of Char variables;
	select count(distinct VARIABLE) into :CVARS              from METAREP.SDTM_VARS where DOMAIN="&mXDS." and TYPE eq "Char"; *Count of Char variables;
quit;

*Add added vars for main domain;
%IF %index(&XDS.,SUPP) lt 1 %THEN %DO; 
	%LET MVARLIST = &MVARLIST. &ADDVARC.  &ADDVARN.; 
	%LET MVARS = %EVAL(%EVAL(%length(%SYSFUNC(compbl(&MVARLIST.)))) - %EVAL(%length(%SYSFUNC(compress(&MVARLIST.)))) + 1); 
	%LET CVARLIST = &CVARLIST. &ADDVARC.; 
	%LET CVARS = %EVAL(%EVAL(%length(%SYSFUNC(compbl(&CVARLIST.)))) - %EVAL(%length(%SYSFUNC(compress(&CVARLIST.)))) + 1); 
	%LET DVARLIST = &DVARLIST. &ADDVARC.  &ADDVARN.; 
%END;

* Order from XLS;
	
	* list variables in order;
%IF %index(&XDS.,SUPP) ge 1 %THEN %DO; 
	%LET ovarlist = ;
%END;

%ELSE %IF "&XDS"="TA" or "&XDS"="TE" or "&XDS"="TV" or "&XDS"="TI" or "&XDS"="TS" or "&XDS"="TX" or "&XDS"="RELREC" %THEN %DO; 
	%LET ovarlist = ;
%END;

%ELSE %IF %upcase(&mXDS.) EQ PC or %upcase(&mXDS.) EQ PP %THEN %DO; 
  PROC SORT DATA = METAREP.SDTM_VARS(where=(DOMAIN="&mXDS.")) OUT = temp;
   BY ORDER;
  RUN;

  DATA _NULL_;
  LENGTH retain_var $1000;
  RETAIN retain_var ' ';
  SET temp end=eof;
  IF _n_ = 1 THEN retain_var = STRIP(VARIABLE);
  ELSE retain_var = STRIP(retain_var)||' '||STRIP(VARIABLE);
  IF eof THEN CALL symput('LISTVAR', retain_var);
RUN;

%LET OVARLIST = retain &LISTVAR;
%END;

%ELSE  %DO;
  PROC SORT DATA = smeta.sdtm_vars_&study.(where=(DOMAIN="&mXDS.")) OUT = temp;
   BY seq;
  RUN;

  DATA _NULL_;
  LENGTH retain_var $1000;
  RETAIN retain_var ' ';
  SET temp end=eof;
  IF _n_ = 1 THEN retain_var = STRIP(VARNAME);
  ELSE retain_var = STRIP(retain_var)||' '||STRIP(VARNAME);
  IF eof THEN CALL symput('LISTVAR', retain_var);
RUN;

	%LET OVARLIST = retain &LISTVAR;
%END;

* Create working data;
data meta_&mXDS.;
set METAREPT.&mXDS.;
run;

%let vname=; 
proc sql noprint;
select catx(' ',name,'char(200)') into :vname separated by ',' 
from dictionary.columns
where upcase(libname)='METAREPT' and upcase(memname)=upcase("&mXDS.") and type='char';
alter table meta_&mXDS.
modify &vname.;
quit;

%if %index(&XDS.,SUPP) GE 1  %then %do;
proc sql noprint;
  alter table SDTM.&XDS.
modify STUDYID char(200)
modify RDOMAIN char(200)
modify USUBJID char(200)
modify IDVAR char(200)
modify IDVARVAL char(200)
modify QNAM char(200)
modify QLABEL char(200)
modify QVAL char(200)
modify QORIG  char(200)
modify QEVAL char(200);
quit; 
%end; 

* Create working data;
data &XDS._;
set meta_&mXDS. SDTM.&XDS.;
data &XDS.;
&OVARLIST.;
set &XDS._;
keep &MVARLIST.;
run;


* Set length and drop variables with all missing values;
%do V=1 %to &MVARS.;

	
	%let CVAR=%scan(&MVARLIST.,&V.); *Loop by all variables;

	data &XDS._tmp;
	set &XDS.;


	%IF %sysfunc(findw(&CVARLIST.,&CVAR.)) %THEN %DO; *Set length;
	&CVAR.=strip(&CVAR.);format &CVAR.;
	run;

		proc sql noprint;
		select max(length(&CVAR.)) into :VARL
		from &XDS._tmp;
		select count(&CVAR.) into :NOMVAR 
		from &XDS._tmp where &CVAR. is not missing; 
		quit;

		proc sql noprint;
		alter table &XDS._tmp modify &CVAR. character(&VARL.);
		quit;
	%END;

	%ELSE %DO; *Drop missing variables;
	run;

		proc sql noprint;
		select count(&CVAR.) into :NOMVAR 
		from &XDS._tmp where &CVAR. is not missing; 
		quit;
	%END;

	data &XDS.;
	set &XDS._tmp;
	%IF (&NOMVAR. eq 0 and %sysfunc(findw(&DVARLIST.,&CVAR))) %THEN %DO;
		drop &CVAR.;
	%END;
	run;

%end;

* Get Label for Domains IdIs 2020-04-29;

%let label=&XDS; /*Initial Value for label in case not found from META */ 

%if %index(&XDS.,SUPP) = 0 %then %do; 
proc sql noprint;
    select CDISC_SYNONYM into :label 
		from  METAREP.CDISC_CT where CODELIST_VALUE="DOMAIN" and CDISC_SUBMISSION_VALUE="&XDS"; 
		quit;
%end; 
 %else %do; 
  %let label =Supplemental Qualifiers for %sysfunc(substr(&XDS.,5));
%end;


* Copy to SDTM and XPT;
data SDTM.&XDS.(label=&label.);
set &XDS.;
run;

PROC DATASETS lib=SDTM;
MODIFY &XDS.;
INFORMAT _all_;
RUN;
QUIT;

LIBNAME xportout xport  "&MNTROOT/code/SDTM/&XDS..xpt";

PROC COPY IN = SDTM OUT = xportout memtype=data;
select &XDS.;
run;

proc datasets library=work kill nolist; run; quit; 

%mend CreateXPT;
