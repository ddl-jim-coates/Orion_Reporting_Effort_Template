%LET STUDY=Test_Study_ABC;
%LET MNTROOT=/mnt;
%put MNTROOT=&MNTROOT;

LIBNAME DERIVED "&MNTROOT/netapp-volumes/Derived_Lite/Prod";
LIBNAME SDTM "&MNTROOT/code/SDTM/prod";
LIBNAME SMETA "&MNTROOT/code/SDTM/Programs/STUFF";

LIBNAME METAREP "&MNTROOT/netapp-volumes/METAREP";
LIBNAME METAREPT "&MNTROOT/netapp-volumes/METAREPT";

options notes mprint nomlogic nosymbolgen validvarname=upcase;
options mautolocdisplay mrecall mautosource sasautos=(
	"&MNTROOT/code/SDTM/Macros" );

proc datasets library=work kill nolist;
	run;

quit;
