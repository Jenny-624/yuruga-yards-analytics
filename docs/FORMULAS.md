# Original Excel formula excerpts

Formulas are taken directly from the workbook. Excel XML compatibility prefixes are retained; referenced sheets and named ranges belong to the private original file.

## Employees

L3

~~~excel
=_xlfn.XLOOKUP(K3,INDEX(SalaryTable,,1),INDEX(SalaryTable,,2))
~~~

M3

~~~excel
=L3*_xlfn.XLOOKUP(K3,INDEX(SalaryTable,,1),INDEX(SalaryTable,,3))
~~~

N3

~~~excel
=L3*_xlfn.IFS(YEARFRAC(F3,FinancialYearStart)<40,5%,YEARFRAC(F3,FinancialYearStart)<50,6%,YEARFRAC(F3,FinancialYearStart)<65,6.5%,YEARFRAC(F3,FinancialYearStart)>=65,7%)
~~~

O3

~~~excel
=_xlfn.LET(_xlpm.Rent,SUMIF('Business Income'!$A:$A,A3,'Business Income'!$E:$E),_xlpm.Rent*_xlfn.IFS(_xlpm.Rent<150000,1.5%,_xlpm.Rent<300000,2%,_xlpm.Rent>=300000,2.5%))
~~~

P3

~~~excel
=L3*_xlfn.IFS(YEARFRAC(I3,FinancialYearStart)<5,0,YEARFRAC(I3,FinancialYearStart)<8,1.5%,YEARFRAC(I3,FinancialYearStart)<11,2.5%,YEARFRAC(I3,FinancialYearStart)<14,3.5%,YEARFRAC(I3,FinancialYearStart)<20,4.5%,YEARFRAC(I3,FinancialYearStart)>=20,5%)
~~~

Q3

~~~excel
=_xlfn.LET(_xlpm.TaxableIncome,L3+P3+O3-N3,_xlpm.Threshold,_xlfn.XLOOKUP(_xlpm.TaxableIncome,INDEX(TaxTable,,1),INDEX(TaxTable,,1),,-1),_xlpm.FixedTax,_xlfn.XLOOKUP(_xlpm.TaxableIncome,INDEX(TaxTable,,1),INDEX(TaxTable,,2),,-1),_xlpm.Rate,_xlfn.XLOOKUP(_xlpm.TaxableIncome,INDEX(TaxTable,,1),INDEX(TaxTable,,3),,-1),_xlpm.FixedTax+(_xlpm.TaxableIncome-_xlpm.Threshold)*_xlpm.Rate)
~~~

R3

~~~excel
=L3+P3+O3-N3-Q3
~~~

## Business Income

F3

~~~excel
=_xlfn.XLOOKUP(A3,Employees!$A:$A,Employees!$J:$J)
~~~

G3

~~~excel
=_xlfn.XLOOKUP(F3,'Constants Sheet'!$N$18:$N$22,'Constants Sheet'!$M$18:$M$22)
~~~

## Properties

F7

~~~excel
=DSUM(_xlnm.Database,F$6,_xlnm.Criteria)
~~~

F8

~~~excel
=DMIN(_xlnm.Database,F$6,_xlnm.Criteria)
~~~

F9

~~~excel
=DAVERAGE(_xlnm.Database,F$6,_xlnm.Criteria)
~~~

F10

~~~excel
=DMAX(_xlnm.Database,F$6,_xlnm.Criteria)
~~~

## Benchmark

B3

~~~excel
=MEDIAN(_xlfn._xlws.FILTER(Properties!F$13:F$1313,Properties!C$13:C$1313=A3))
~~~

C3

~~~excel
=_xlfn.XLOOKUP(_xlfn.XLOOKUP(UPPER(A3),'Suburb to SA2'!$B:$B,'Suburb to SA2'!$F:$F),'ABS Data - Median Weekly Rent'!$A:$A,'ABS Data - Median Weekly Rent'!$C:$C)
~~~

D3

~~~excel
=_xlfn.XLOOKUP(UPPER(A3),'Suburb to SA2'!$B:$B,'Suburb to SA2'!$E:$E)
~~~

E3

~~~excel
=_xlfn.XLOOKUP(UPPER(A3),'Suburb to SA2'!$B:$B,'Suburb to SA2'!$D:$D)
~~~

## Office Redistribution

B10

~~~excel
=COUNTIF(Properties!$C$13:$C$1313,B3)
~~~

AQ22

~~~excel
=SUM(B22:AO22)
~~~

AR22

~~~excel
=SUMPRODUCT(B22:AO22,$B$10:$AO$10)
~~~

B28

~~~excel
=SUM(B22:B26)
~~~

B29

~~~excel
=SUMPRODUCT(B22:B26,B14:B18)
~~~

AQ29

~~~excel
=SUM(B29:AO29)
~~~

