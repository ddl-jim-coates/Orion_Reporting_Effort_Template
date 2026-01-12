/*** VS domain  ***/
* 1 Create code XLS and modify;         *%createdomain(dm=VS,modxls=YES,postfix=_tmp); 
* 1.1 Modify PreProc and XLS;
* 2 Create SAS code;                    %createdomain(dm=VS,modxls=NEW,xtometa=YES); 
* 2.1 Modify Code, PreProc and XLS;
* 3 Execute code;                       %createdomain(dm=VS,keys=USUBJID); 
