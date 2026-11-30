*--------------------------------Accessing Data-------------------------------------;

* Creating a macrovariable to replace the filepath;
%let result=.;

*Ensuring the excel workbook adheres to SAS naming conventions;
options validvarname=v7;

* Turning on graphics;
ods graphics on;

*Creating a library called PROJECT (bundle: a local work-backed library with a small sample of the workbook's columns);
libname PROJECT "%sysfunc(pathname(work))";

data project.cardiovascular;
	input age sex cp trtbps chol fbs thalachh;
	datalines;
54 0 3 110 168 0 146
71 0 1 110 172 1 153
38 0 0 190 258 0 172
41 0 0 170 162 0 105
69 0 2 170 186 0 173
53 0 0 140 245 0 170
38 0 1 180 324 1 140
63 1 2 150 213 0 189
49 0 2 190 276 1 157
52 0 0 190 257 0 143
43 1 3 110 321 0 171
70 1 2 160 302 1 174
63 0 0 150 271 0 107
53 1 2 170 321 1 102
63 1 1 120 276 0 127
52 0 1 170 250 1 110
44 1 3 190 221 0 155
69 1 3 160 324 1 129
43 0 1 130 209 0 101
65 0 2 150 151 0 153
68 1 2 130 326 0 158
77 1 3 170 250 0 161
74 1 0 140 167 0 156
44 0 2 110 176 0 172
43 0 2 110 168 0 178
58 0 2 160 304 1 160
41 0 3 180 272 1 139
39 0 0 160 217 1 188
44 0 1 190 242 0 188
68 0 2 120 328 1 166
57 0 2 140 286 1 181
48 0 1 170 208 0 166
65 1 0 110 221 1 133
46 1 3 160 243 0 128
40 0 3 140 236 0 161
73 0 3 160 314 0 184
41 1 1 180 195 1 181
55 0 3 180 252 0 120
44 0 0 130 301 1 183
43 1 2 130 290 0 102
;
run;

*---------------------------Exploring and Validating Data---------------------------;

* Listing important indicators of heart disease with maximum heart rate in descending order;
%let heartRate=160;
%let bloodPressure=180;
%let cholesterol=200;

proc sort data=project.cardiovascular out=myocardial;
	by DESCENDING thalachh;
run;

proc print data=myocardial label;
	var age sex thalachh trtbps chol fbs cp;
	where thalachh >= &heartRate or trtbps >= &bloodPressure or chol >= &cholesterol;
	label sex='Sex: Male = 1, Female = 0' 
		thalachh='Maximum Heart Rate'
		trtbps='Resting Systolic BP (on admission)' 
 		chol='Total Cholesterol'
 		fbs='Fasting Blood Sugar > 6.7mmol/L (1 = true, 0 = false)' 
		cp='Angina Chest Pain (1 = typical; 2 = Atypical; 3= Non-anginal; 0 = Asymptomatic)';
run;

* Generating a report that lists the column names, data types (numeric/char), and length;
proc contents data=project.cardiovascular;
run;

* Calculating summary statistics;
proc means data=project.cardiovascular;
	var age trtbps chol thalachh;
run;

* Examines extreme values;
proc univariate data=project.cardiovascular;
	var trtbps chol thalachh;
run;

* Lists unique values and frequencies for 10 rows;
proc freq data=project.cardiovascular (obs=10);
 	tables age sex trtbps chol fbs thalachh;
run;

proc sort data=project.cardiovascular out=work.hearthealth;
	where cp=3 or trtbps >=180;
	by descending cp;
run;

*-------------------------------Analyzing and Reporting Data-------------------------------;

* Frequency reports and graphs for the selected data;
ods noproctitle;
title "Cardiovascular Risk Assessment";
proc freq data=project.cardiovascular order=freq nlevels;
    tables trtbps chol fbs thalachh / 
           nocum plots=freqplot(orient=horizontal scale=percent);
    label trtbps="Blood Pressure"
          chol="Cholesterol"
          fbs="Fasting Blood Sugar"
          thalachh="Resting Heart Rate";
run;

* Preparing statistical bar chart graphics and customizing the appearance of the graph;
title "Cardiovascular Risk Assessment - Blood Pressure";
proc sgplot data=project.cardiovascular;
	where trtbps >= 160;
    hbar trtbps / group=trtbps seglabel
                  fillattrs=(transparency=0.5) dataskin=crisp;
    keylegend / opaque across=1 position=bottomright
                location=inside;
    xaxis grid;
    label trtbps="Systolic BP";
run;
	
*-------------------------------Exporting Results-------------------------------;

* Exporting correlation results to an Excel file and renaming the sheet;
ods excel file="&result/cardiovascularRisk.xlsx" 
		  style=analysis
		  options(sheet_name='BP_Chol_Correlation');

title "Correlation of Blood Pressure and Cholesterol";
proc sgscatter data=project.cardiovascular;
	plot trtbps*chol;
run;

ods excel close;
	
* Removing an active connection to the file;
libname project clear;

ods proctitle;
title;