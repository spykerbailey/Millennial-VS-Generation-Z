/*====================================================================
  MILLENNIALS VS GEN Z: PRICED OUT & PAYCHECK STRETCHED
  Bailey Spyker | Faculty advisor: Susan Mathews Hardy

  Primary comparisons are unweighted. Household ownership/income do
  not establish personal ownership/earnings or financial independence.
====================================================================*/

/* 1. FILES AND SETTINGS */
%let project_root=/home/u64193246/Millennials VS Gen Z;
%let cpi_factor=%sysevalf(313.7/218.1);
%let repetitions=10000;

options validvarname=v7 nodate nonumber nomprint;
ods select all;
ods exclude none;
ods graphics on;
title;
footnote;

/* 2. SMALL IMPORT AND VALIDATION HELPERS */
%macro hasvar(ds,var);
    %local id n rc;
    %let id=%sysfunc(open(&ds,i));
    %let n=0;
    %if &id %then %do;
        %let n=%sysfunc(varnum(&id,&var));
        %let rc=%sysfunc(close(&id));
    %end;
    %if &n>0 %then 1;
    %else 0;
%mend;

%macro require(ds,vars);
    %local i v;
    %if not %sysfunc(exist(&ds)) %then %do;
        %put ERROR: Dataset &ds does not exist.;
        %abort cancel;
    %end;
    %do i=1 %to %sysfunc(countw(&vars));
        %let v=%scan(&vars,&i);
        %if not %hasvar(&ds,&v) %then %do;
            %put ERROR: &v is missing from &ds. Check the worksheet and headers.;
            %abort cancel;
        %end;
    %end;
%mend;

%macro import(file=,sheet=,out=);
    %if not %sysfunc(fileexist(&project_root/&file)) %then %do;
        %put ERROR: Missing file &project_root/&file.;
        %abort cancel;
    %end;
    proc import datafile="&project_root/&file"
        out=&out dbms=xlsx replace;
        sheet="&sheet";
        getnames=yes;
    run;
    %if &syserr>4 %then %do;
        %put ERROR: Import failed. Review the SAS log.;
        %abort cancel;
    %end;
%mend;

/* Preserve the original SERIALNO representation without numeric rounding. */
%macro serial(ds);
    %local id vn typ rc;
    %let id=%sysfunc(open(&ds,i));
    %let vn=%sysfunc(varnum(&id,SERIALNO));
    %let typ=%sysfunc(vartype(&id,&vn));
    %let rc=%sysfunc(close(&id));
    %if &typ=N %then %do;
        if missing(SERIALNO) then SerialKey='';
        else SerialKey=strip(put(SERIALNO,best32.));
    %end;
    %else %do;
        SerialKey=strip(SERIALNO);
    %end;
%mend;

%macro getstate(ds);
    %global statevar;
    %if %hasvar(&ds,ST) %then %let statevar=ST;
    %else %if %hasvar(&ds,STATE) %then %let statevar=STATE;
    %else %do;
        %put ERROR: Neither ST nor STATE is present in &ds.;
        %abort cancel;
    %end;
%mend;

%import(file=Person Level 2010.xlsx,
    sheet=ss10pga (2),out=work.raw_p10);
%import(file=Personal Level 2024.xlsx,
    sheet=Sheet 1 - psam_p13 (2),out=work.raw_p24);
%import(file=Housing Level 2010.xlsx,
    sheet=ss10hga (2),out=work.raw_h10);
%import(file=Housing Level 2024.xlsx,
    sheet=Sheet 1 - psam_h13 (2),out=work.raw_h24);

/* 3. LABELS AND COLORS */
proc format;
    value yr
        2010="2010 Millennials"
        2024="2024 Gen Z";
    value housing_status
        1="Owned With a Mortgage or Loan"
        2="Owned Without a Mortgage or Loan"
        3="Rented"
        4="Occupied Without Paying Rent";
    value living_relationship
        1="Householder"
        2="Spouse of Householder"
        3="Unmarried Partner of Householder"
        4="Child/Stepchild of Householder"
        5="Other Relative of Householder"
        6="Other Nonrelative of Householder";
run;

/* 4. PREPARE THE PERSON RECORDS */
%macro person(ds=,out=,year=,rel=);
    %require(&ds,SERIALNO AGEP &rel);
    %getstate(&ds);
    data &out;
        set &ds;
        length SerialKey $32;
        Year=&year;
        %serial(&ds);
        State_N=input(strip(vvaluex("&statevar")),?? best32.);
        Age=input(strip(vvaluex("AGEP")),?? best32.);
        RelRaw=input(strip(vvaluex("&rel")),?? best32.);
        %if %hasvar(&ds,SPORDER) %then %do;
            PersonOrder=input(strip(vvaluex("SPORDER")),?? best32.);
        %end;
        %else %do;
            PersonOrder=.;
        %end;
        if State_N ne 13 or missing(Age) or Age<22 or Age>27 then delete;
        if &year=2010 then do;
            select(RelRaw);
                when(0) Relationship=1;
                when(1) Relationship=2;
                when(13) Relationship=3;
                when(2,3,4) Relationship=4;
                when(5,6,7,8,9,10) Relationship=5;
                when(11,12,14,15) Relationship=6;
                when(16,17) Relationship=7;
                otherwise Relationship=.;
            end;
        end;
        else do;
            select(RelRaw);
                when(20) Relationship=1;
                when(21,23) Relationship=2;
                when(22,24) Relationship=3;
                when(25,26,27) Relationship=4;
                when(28,29,30,31,32,33) Relationship=5;
                when(34,35,36) Relationship=6;
                when(37,38) Relationship=7;
                otherwise Relationship=.;
            end;
        end;
        keep Year SerialKey PersonOrder Age Relationship;
    run;
%mend;
%person(ds=work.raw_p10,out=work.p10,year=2010,rel=RELP);
%person(ds=work.raw_p24,out=work.p24,year=2024,rel=RELSHIPP);
data work.person_analysis;
    set work.p10 work.p24;
run;

/* 5. PREPARE OCCUPIED HOUSING RECORDS AND ADJUST DOLLARS */
%macro housing(ds=,out=,year=,type=);
    %require(&ds,SERIALNO &type NP TEN ADJINC ADJHSG HINCP GRNTP VALP);
    %getstate(&ds);
    data &out;
        set &ds;
        length SerialKey $32;
        Year=&year;
        %serial(&ds);
        State_N=input(strip(vvaluex("&statevar")),?? best32.);
        UnitType=input(strip(vvaluex("&type")),?? best32.);
        HouseholdSize=input(strip(vvaluex("NP")),?? best32.);
        if State_N ne 13 or UnitType ne 1 or HouseholdSize<=0 then delete;
        Tenure=input(strip(vvaluex("TEN")),?? best32.);
        AdjIncome=input(strip(vvaluex("ADJINC")),?? best32.);
        AdjHousing=input(strip(vvaluex("ADJHSG")),?? best32.);
        IncomeRaw=input(strip(vvaluex("HINCP")),?? best32.);
        RentRaw=input(strip(vvaluex("GRNTP")),?? best32.);
        ValueRaw=input(strip(vvaluex("VALP")),?? best32.);
        if Year=2010 then CPI=&cpi_factor;
        else CPI=1;
        HouseholdIncome2024=IncomeRaw*(AdjIncome/1000000)*CPI;
        GrossRent2024=RentRaw*(AdjHousing/1000000)*CPI;
        PropertyValue2024=ValueRaw*CPI;
        keep Year SerialKey Tenure HouseholdSize AdjIncome AdjHousing
            HouseholdIncome2024 GrossRent2024 PropertyValue2024;
    run;
%mend;
%housing(ds=work.raw_h10,out=work.h10,year=2010,type=TYPE);
%housing(ds=work.raw_h24,out=work.h24,year=2024,type=TYPEHUGQ);
data work.housing_all;
    set work.h10 work.h24;
run;

/* Validate housing keys and adjustment factors before linking. */
proc sort data=work.housing_all out=work.housing_unique
    dupout=work.duplicate_housing_keys nodupkey;
    by Year SerialKey;
run;
proc sql noprint;
    select count(*) into :duplicate_housing trimmed
        from work.duplicate_housing_keys;
    select count(*) into :bad_housing trimmed from work.housing_all
        where missing(SerialKey) or missing(AdjIncome) or AdjIncome<100000
        or missing(AdjHousing) or AdjHousing<100000;
    select count(*) into :bad_person trimmed from work.person_analysis
        where missing(SerialKey);
    create table work.duplicate_person_keys as
    select Year,SerialKey,PersonOrder,count(*) as Copies
    from work.person_analysis where not missing(PersonOrder)
    group by Year,SerialKey,PersonOrder having count(*)>1;
    select count(*) into :duplicate_person trimmed
        from work.duplicate_person_keys;
quit;
%macro check_inputs;
    %if &duplicate_housing>0 or &bad_housing>0 or &bad_person>0
        or &duplicate_person>0 %then %do;
        %put ERROR: Duplicate/missing identifiers or invalid adjustment factors.;
        %put ERROR: Inspect WORK duplicate tables and input worksheets.;
        %abort cancel;
    %end;
%mend;
%check_inputs;

/* 6. MATCH EACH YEAR SEPARATELY; COUNT EACH HOUSEHOLD ONCE */
proc sql;
    create table work.eligible_households as
    select distinct Year,SerialKey from work.person_analysis;
    create table work.housing_analysis as
    select h.* from work.housing_unique h
    inner join work.eligible_households p
        on h.Year=p.Year and h.SerialKey=p.SerialKey
    order by h.Year,h.SerialKey;
    create table work.person_housing as
    select p.* from work.person_analysis p
    inner join work.housing_unique h
        on p.Year=h.Year and p.SerialKey=h.SerialKey;
    create table work.join_audit as
    select Year,count(*) as Matched_Person_Rows,
        count(distinct SerialKey) as Unique_Households
    from work.person_housing group by Year;
quit;

/* Preserve the original distinct samples:
   - Table 1: positive-income renters with reported gross rent.
   - Figure 3/permutation: all positive-income rent-paying households.
   - Figure 4: owners with both income and property value available.
   WORK.JOIN_AUDIT and WORK.ANALYSIS_UNIVERSES retain denominator checks. */
data work.poster_renters;
    set work.housing_analysis;
    where Tenure=3 and HouseholdIncome2024>0
        and not missing(GrossRent2024);
run;
data work.renter_income;
    set work.housing_analysis;
    where Tenure=3 and HouseholdIncome2024>0;
    keep Year HouseholdIncome2024;
run;
data work.regression_input;
    set work.housing_analysis;
    where Tenure in(1,2) and not missing(HouseholdIncome2024)
        and not missing(PropertyValue2024);
    keep Year HouseholdIncome2024 PropertyValue2024;
run;
proc sql;
    create table work.analysis_universes as
    select Year,'Table 1' as Analysis length=35,count(*) as N
        from work.poster_renters group by Year
    union all
    select Year,'Figure 3: renter income',count(*)
        from work.renter_income group by Year
    union all
    select Year,'Figure 4: owner regression',count(*)
        from work.regression_input group by Year;
quit;

/* 7. TWO STACKED BAR CHARTS, WITH THE ORIGINAL SHADES */
%macro stacked(ds=,var=,fmt=,name=,heading=,subtitle=,legend=,axis=,max=,white=);
    data work.&name._input;
        set &ds;
        if Year in(2010,2024) and &var>=1 and &var<=&max;
        Group=&var;
        keep Year Group;
    run;
    proc freq data=work.&name._input noprint;
        tables Year*Group / out=work.&name._counts;
    run;
    proc sql;
        create table work.&name._totals as
        select Year,sum(Count) as YearTotal
        from work.&name._counts group by Year;
        create table work.&name._percentages as
        select a.Year,a.Group,a.Count,b.YearTotal,
            a.Count/b.YearTotal as Proportion
        from work.&name._counts a
        inner join work.&name._totals b on a.Year=b.Year
        order by a.Year,a.Group;
    quit;
    data work.&name._colors;
        length ID $12 Value $60 FillColor $8;
        array shades[6] $8 _temporary_
            ('CX9A1900' 'CXB34733' 'CXC77566'
             'CXD9A399' 'CXE8C8C2' 'CXF5E6E3');
        ID='chart';
        do Group=1 to &max;
            Value=strip(put(Group,&fmt..));
            FillColor=shades[Group];
            output;
        end;
        keep ID Value FillColor;
    run;
    data work.&name._labels;
        set work.&name._percentages;
        by Year Group;
        length function $8 x1space y1space $12 xc1 $30 label $20
            textcolor $8 textweight $8 anchor $12;
        retain RunningTotal;
        if first.Year then RunningTotal=0;
        y1=RunningTotal+Proportion/2;
        RunningTotal=RunningTotal+Proportion;
        function='text';
        x1space='datavalue'; y1space='datavalue';
        xc1=strip(put(Year,yr.));
        label=strip(put(Proportion,percent8.1));
        anchor='center'; textsize=9; textweight='bold';
        if Group<=&white then textcolor='white';
        else textcolor='black';
    run;
    ods graphics / width=10.25in height=6.45in;
    title "&heading";
    title2 "&subtitle";
    proc sgplot data=work.&name._percentages
        dattrmap=work.&name._colors sganno=work.&name._labels;
        vbarparm category=Year response=Proportion /
            group=Group attrid=chart groupdisplay=stack
            grouporder=ascending barwidth=.55 nooutline;
        xaxis label='Comparison Group' discreteorder=unformatted
            valueattrs=(size=10) labelattrs=(size=11);
        yaxis label="&axis" values=(0 to 1 by .1)
            offsetmin=0 offsetmax=0 grid
            valueattrs=(size=10) labelattrs=(size=11);
        keylegend / title="&legend" position=bottom across=2
            valueattrs=(size=9) titleattrs=(size=10);
        format Year yr. Group &fmt.. Proportion percent8.1;
    run;
    title;
%mend;

%stacked(ds=work.housing_analysis,var=Tenure,fmt=housing_status,
    name=ownership,heading=Figure 1: Home Ownership and Rental Status,
    subtitle=Georgia households containing adults ages 22-27,
    legend=Home Ownership and Rental Status,
    axis=Percentage of Households,max=4,white=2);
%stacked(ds=work.person_housing,var=Relationship,fmt=living_relationship,
    name=relationship,heading=Figure 2: Relationship to the Householder,
    subtitle=Georgia adults ages 22-27 in occupied housing,
    legend=Relationship to the Householder,
    axis=Percentage of Young Adults,max=6,white=3);

/* 8. INCOME PERMUTATION: ORIGINAL STUDENTIZED MEAN COMPARISON
   This evaluates means, NOT medians. Preserve original group sizes. */
proc sort data=work.renter_income;
    by Year;
run;
proc sql noprint;
    select count(*) into :n2010 trimmed from work.renter_income where Year=2010;
    select count(*) into :n2024 trimmed from work.renter_income where Year=2024;
quit;
%macro income_permutation;
    %if &n2010<2 or &n2024<2 %then %do;
        %put ERROR: At least two renter households are required per year.;
        %abort cancel;
    %end;
    data work.income_permutation_results;
        array income[%eval(&n2010+&n2024)] _temporary_;
        call streaminit(3153);
        N2010=&n2010; N2024=&n2024; TotalN=N2010+N2024;
        Sum2010=0; Sum2024=0; SqSum2010=0; SqSum2024=0;
        do j=1 to TotalN;
            set work.renter_income;
            income[j]=HouseholdIncome2024;
            if j<=N2010 then do;
                Sum2010=Sum2010+income[j];
                SqSum2010=SqSum2010+income[j]**2;
            end;
            else do;
                Sum2024=Sum2024+income[j];
                SqSum2024=SqSum2024+income[j]**2;
            end;
        end;
        Mean2010=Sum2010/N2010; Mean2024=Sum2024/N2024;
        Var2010=max(0,(SqSum2010-Sum2010**2/N2010)/(N2010-1));
        Var2024=max(0,(SqSum2024-Sum2024**2/N2024)/(N2024-1));
        MeanDifference=Mean2024-Mean2010;
        ObservedSE=sqrt(Var2010/N2010+Var2024/N2024);
        if ObservedSE<=0 then do;
            put 'ERROR: Income has insufficient variation.';
            abort cancel;
        end;
        ObservedT=MeanDifference/ObservedSE;
        TotalSum=Sum2010+Sum2024;
        TotalSqSum=SqSum2010+SqSum2024;
        Repetitions=&repetitions; ExtremeCount=0;
        do i=1 to Repetitions;
            /* Fisher-Yates shuffle, matching the original code. */
            do j=TotalN to 2 by -1;
                k=floor(rand('uniform')*j)+1;
                temp=income[j]; income[j]=income[k]; income[k]=temp;
            end;
            PermSum2010=0; PermSqSum2010=0;
            do j=1 to N2010;
                PermSum2010=PermSum2010+income[j];
                PermSqSum2010=PermSqSum2010+income[j]**2;
            end;
            PermSum2024=TotalSum-PermSum2010;
            PermSqSum2024=TotalSqSum-PermSqSum2010;
            PermVar2010=max(0,
                (PermSqSum2010-PermSum2010**2/N2010)/(N2010-1));
            PermVar2024=max(0,
                (PermSqSum2024-PermSum2024**2/N2024)/(N2024-1));
            PermSE=sqrt(PermVar2010/N2010+PermVar2024/N2024);
            if PermSE<=0 then do;
                put 'ERROR: A permutation has zero standard error.';
                abort cancel;
            end;
            PermT=(PermSum2024/N2024-PermSum2010/N2010)/PermSE;
            if abs(PermT)>=abs(ObservedT) then ExtremeCount=ExtremeCount+1;
        end;
        PermutationP=(ExtremeCount+1)/(Repetitions+1);
        output;
        keep N2010 N2024 Mean2010 Mean2024 MeanDifference
            ObservedT Repetitions ExtremeCount PermutationP;
        stop;
    run;
%mend;
%income_permutation;
data _null_;
    set work.income_permutation_results;
    call symputx('income_p_label',catx(' ','Permutation p',
        strip(put(PermutationP,pvalue8.4))),'G');
run;

/* FIGURE 3: INCOME BOXPLOT WITH THE PERMUTATION P-VALUE */
ods graphics / width=11.17in height=7.71in;
title 'Figure 3: Annual Household Income Among Renters';
title2 'Georgia households containing adults ages 22-27';
proc sgplot data=work.renter_income;
    vbox HouseholdIncome2024 / category=Year fillattrs=(color=CX9A1900);
    inset "&income_p_label" "&repetitions permutations" /
        position=topleft border opaque textattrs=(size=10);
    xaxis label='Comparison Group' discreteorder=unformatted;
    yaxis label='Annual Household Income in 2024 Dollars' grid;
    format Year yr. HouseholdIncome2024 dollar14.0;
run;
title;

/* 9. TABLE 1: THE SAME MEDIAN TABLE AS BEFORE */
proc means data=work.poster_renters nway noprint;
    class Year;
    var HouseholdIncome2024 GrossRent2024;
    output out=work.renter_summary median= / autoname;
run;
proc sql;
    create table work.renter_percent_changes as
    select
        a.HouseholdIncome2024_Median as MedianIncome2010,
        b.HouseholdIncome2024_Median as MedianIncome2024,
        (b.HouseholdIncome2024_Median/a.HouseholdIncome2024_Median-1)
            as IncomeChange,
        a.GrossRent2024_Median as MedianRent2010,
        b.GrossRent2024_Median as MedianRent2024,
        (b.GrossRent2024_Median/a.GrossRent2024_Median-1) as RentChange
    from work.renter_summary a,work.renter_summary b
    where a.Year=2010 and b.Year=2024;
quit;
title 'Table 1';
proc print data=work.renter_percent_changes noobs;
    var MedianIncome2010 MedianIncome2024 IncomeChange
        MedianRent2010 MedianRent2024 RentChange;
    format MedianIncome2010 MedianIncome2024 dollar14.0
        MedianRent2010 MedianRent2024 dollar10.0
        IncomeChange RentChange percent8.1;
run;
title;

/* 10. REGRESSION-SLOPE PERMUTATIONS, SEPARATELY WITHIN EACH YEAR */
%macro slope_permutation(year=,seed=);
    %local n;
    proc sql noprint;
        select count(*) into :n trimmed from work.regression_input
            where Year=&year;
    quit;
    %if &n<3 %then %do;
        %put ERROR: Figure 4 requires at least three owner households in &year.;
        %abort cancel;
    %end;
    data work.slope_&year;
        array income[&n] _temporary_;
        array property[&n] _temporary_;
        call streaminit(&seed);
        N=0; SumIncome=0; SumProperty=0;
        do until(LastHousehold);
            set work.regression_input(where=(Year=&year)) end=LastHousehold;
            N=N+1;
            income[N]=HouseholdIncome2024;
            property[N]=PropertyValue2024;
            SumIncome=SumIncome+income[N];
            SumProperty=SumProperty+property[N];
        end;
        MeanIncome=SumIncome/N; MeanProperty=SumProperty/N;
        SSIncome=0; SSProperty=0; CrossProduct=0;
        do j=1 to N;
            income[j]=income[j]-MeanIncome;
            property[j]=property[j]-MeanProperty;
            SSIncome=SSIncome+income[j]**2;
            SSProperty=SSProperty+property[j]**2;
            CrossProduct=CrossProduct+income[j]*property[j];
        end;
        if SSIncome<=0 or SSProperty<=0 then do;
            put 'ERROR: Figure 4 variables have insufficient variation.';
            abort cancel;
        end;
        ObservedSlope=CrossProduct/SSIncome;
        ObservedIntercept=MeanProperty-ObservedSlope*MeanIncome;
        ObservedR=CrossProduct/sqrt(SSIncome*SSProperty);
        Repetitions=&repetitions; ExtremeCount=0;
        do i=1 to Repetitions;
            do j=N to 2 by -1;
                k=floor(rand('uniform')*j)+1;
                temp=property[j]; property[j]=property[k]; property[k]=temp;
            end;
            PermCrossProduct=0;
            do j=1 to N;
                PermCrossProduct=PermCrossProduct+income[j]*property[j];
            end;
            PermutationSlope=PermCrossProduct/SSIncome;
            if abs(PermutationSlope)>=abs(ObservedSlope) then
                ExtremeCount=ExtremeCount+1;
        end;
        Year=&year;
        PermutationP=(ExtremeCount+1)/(Repetitions+1);
        output;
        keep Year N ObservedSlope ObservedIntercept ObservedR
            Repetitions ExtremeCount PermutationP;
        stop;
    run;
%mend;
%slope_permutation(year=2010,seed=2010);
%slope_permutation(year=2024,seed=2024);
data work.figure4_permutation_results;
    set work.slope_2010 work.slope_2024;
    length SlopeText PValueText CorrelationText $80;
    SlopeText=cats('Slope = ',strip(put(ObservedSlope,12.3)));
    PValueText=catx(' ','Permutation p',strip(put(PermutationP,pvalue8.4)));
    CorrelationText=cats('Pearson r = ',strip(put(ObservedR,8.3)));
run;
proc sql;
    create table work.figure4_plot_data as
    select a.*,b.SlopeText,b.PValueText,b.CorrelationText
    from work.regression_input a
    left join work.figure4_permutation_results b on a.Year=b.Year
    order by a.Year;
quit;

/* FIGURE 4: ORIGINAL REGRESSION PANELS WITH BOXED STATISTICS */
ods graphics / width=10.25in height=6.45in;
title 'Figure 4: Relationship Between Household Income and Property Value';
title2 'Owner-occupied Georgia households containing adults ages 22-27';
proc sgpanel data=work.figure4_plot_data;
    panelby Year / columns=2 novarname headerattrs=(size=10);
    reg x=HouseholdIncome2024 y=PropertyValue2024 /
        markerattrs=(symbol=circlefilled color=CX9A1900 size=3)
        lineattrs=(color=CX9A1900 thickness=2);
    inset SlopeText PValueText CorrelationText /
        nolabel position=topleft border opaque backcolor=white
        textattrs=(size=10);
    colaxis label='Annual Household Income in 2024 Dollars' grid;
    rowaxis label='Estimated Property Value in 2024 Dollars' grid;
    format Year yr. HouseholdIncome2024 dollar14.0
        PropertyValue2024 dollar14.0;
run;
title;
footnote;
