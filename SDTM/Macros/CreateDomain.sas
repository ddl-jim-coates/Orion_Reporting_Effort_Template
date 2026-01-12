/*** Parameters
DM: 	domain abreviation (e.g. AE)
KEYS: 	common variables in all datasets sorted and merged
MODXLS: how to use CODE xls
			YES-> export rules from META data, 
			NEW-> import modified XLS, 
        	NO-> no modification needed/executing code;
XTOMETA: YES -> create study specific META data
		
***/

%MACRO CreateDomain(dm=,addvarc=,addvarn=,keys=USUBJID,modxls=NO,xtometa=NO,postfix=); 
%GLOBAL domain;
%LET domain=&dm;
filename SDTMCODE "&MNTROOT/code/SDTM/Programs/STUFF/&DOMAIN._CODE&postfix..xlsx";

%IF %upcase("&MODXLS.") eq "YES" %THEN %DO;

			/****************************************************************************
								Step 1: Create/Modify code excel
			****************************************************************************/
			 * 1.2a Exprt CODE to excel;

            /*Add option to add custom codelist */ 
            data meta_rules;
			 format study seq domain varname label type codelist;
			 set smeta.meta_rules(where=(domain="&DOMAIN."));
			 length codelist $20.;
             if CT_CODELIST ne "" then CODELIST = "("||strip(CT_CODELIST)||")";  /* Add parenthesis to codelists coming from metadata */ 
			run;
			
			proc export data=meta_rules(where=(domain="&DOMAIN.") drop=CT_CODELIST) outfile=SDTMCODE dbms=xlsx replace;
			run;

			* 1.2b  Add sheet for valuelevel and codelists and datasets;
            proc sql noprint;
            create table valuelevel
			(Dataset varchar , Variable varchar ,Where varchar ,  DataType varchar, 
            Codelist  varchar , Origin varchar,Specification varchar);
			quit;

			proc export data=valuelevel dbms=xlsx outfile=SDTMCODE replace;sheet="ValueLevel";
			run;

            proc sql noprint;
            create table codelist
			(ID	varchar , Name varchar,  NCI_Codelist_Code varchar label ="NCI Codelist Code",	Data_Type varchar label ="Data Type",
           	Term varchar,NCI_Term_Code varchar label ="NCI Term Code", Decoded_Value varchar label ="Decoded Value");
			quit;

			proc export data=codelist dbms=xlsx outfile=SDTMCODE replace;sheet="Codelist";
			run;

            proc sql noprint;
            create table Dataset
			(Dataset varchar,Description varchar,Class varchar,	Structure varchar,Key_Variables varchar label="Key Variables");
			quit;

			proc export data=Dataset dbms=xlsx outfile=SDTMCODE replace;sheet="Dataset";
			run;
%END;

%ELSE %IF %upcase("&MODXLS.") eq "NEW" %THEN %DO;

			* 1.1 Import CODE excel as SAS data;
			proc import datafile=SDTMCODE out=&DOMAIN._CODE dbms=xlsx replace;	run;
			data &DOMAIN._CODE;set &DOMAIN._CODE;
				study="&STUDY.";	domain="&domain";
			run;
			/****************************************************************************
						Step 2: Create SAS Code
			****************************************************************************/
			%CreateCode(DOMAIN=&domain., ADDVARS=&addvarc. &addvarn., CODEDATA=&DOMAIN._CODE, SASCODE=&DOMAIN..SAS, KEYVAR=&keys.);
%END;

%ELSE %DO;

			/****************************************************************************
							Step 3: Execute code and create XPT
			****************************************************************************/
			%include "&MNTROOT/code/SDTM/Programs/&DOMAIN..SAS";
			%CreateXPT(XDS=&DOMAIN., ADDVARC=&addvarc., ADDVARN=&addvarn.); 

			FILENAME SUPPDATA "&MNTROOT/code/SDTM/SUPP&DOMAIN..SAS7BDAT";
			%IF %SYSFUNC(FEXIST(SUPPDATA)) %THEN %DO;  
				%CreateXPT(XDS=SUPP&DOMAIN.); 
			%END;
%END;

%IF %UPCASE("&XTOMETA.") eq "YES" %THEN %DO; 
			/****************************************************************************
						Step 4: Export to meta data SDTM_VARS
			****************************************************************************/
			proc import datafile=SDTMCODE out=&DOMAIN._CODE dbms=xlsx replace; run;

			*METADATA;
			data &DOMAIN._CODE;	set &DOMAIN._CODE(drop=STUDY DOMAIN /*crfversion*/);
				study="&STUDY."; domain="&domain";  *  crfversion="&CRFVERSION.";
              
			keep  study /*crfversion*/ domain seq codelist varname specification rule origin comment SOURCEDD SOURCEVAR;
			proc sort data=&DOMAIN._CODE;
				by varname sourcevar;
			run;

	%LET sdtmvars = sdtm_vars;
	%IF %upcase(&DOMAIN.) EQ PC or %upcase(&DOMAIN.) EQ PP %THEN %DO; 
		%LET sdtmvars = pcpp_vars;
	%END;

			* Initial files;
			FILENAME RULEDATA "&MNTROOT/code/SDTM/Programs/STUFF/&sdtmvars._&STUDY..sas7bdat";
			%IF %SYSFUNC(FEXIST(RULEDATA)) %THEN %DO;  
				%PUT Appending RULEDATA: &sdtmvars._&STUDY..sas7bdat;
			%END;
			%ELSE %DO;
				data SMETA.&sdtmvars._&STUDY.;
				set metarept.study_sdtm_vars(where=(domain="XYZ"));
				run;
			%END;

			* Get variable info;
			proc sort nodupkey data=METAREP.SDTM_VARS(where=(domain eq "&domain.")) out=SDTMVARS
				(keep=VARIABLE /*OBSERVATION_CLASS*/ LABEL TYPE CT ROLE CORE);
				by VARIABLE;			
			data SDTMVARS;
				retain VARIABLE LABEL TYPE CT ROLE CORE;
			set SDTMVARS;
				ROLE=tranwrd(ROLE,"Qualifier"," Qualifier");
				rename 
					VARIABLE=VARNAME
					CT=CT_CODELIST
				;
			run;

			proc sql noprint ;
             alter table SDTMVARS
  			modify LABEL char(52) format=$52.
  			modify VARIABLE char(8) format=$8.
			modify VARNAME char(8) format=$8.
  			modify ROLE char(18) format=$18.
  			modify CORE char(8) format=$8.;
           quit;

			* Combine;
			data sdtm_vars_&domain.(drop=codelist);
			    length varname $8.;
				merge  &domain._code sdtmvars;
				by varname;

			/*Update IdIs: Option to add custom codelists and delete existing ones*/ 
			CT_CODELIST = CODELIST; 
			run;



			* Add to META;
			data SMETA.&sdtmvars._&STUDY.;
				set metarept.study_sdtm_vars sdtm_vars_&domain. SMETA.&sdtmvars._&STUDY.(where=(domain ne "&DOMAIN."));
				if DOMAIN="" or STUDY="" then delete;
				proc sort;by domain study seq;
			run;
%END;

proc datasets library=work kill nolist; run; quit; 

%MEND CreateDomain;