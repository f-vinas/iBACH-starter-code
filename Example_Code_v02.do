* %%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
* DESCRIPTION: CODE IMPORTING ALL iBACH DATA AND CONSOLIDATE THEM INTO A SINGLE FILES
*
* AUTHOR: Frédéric VINAS (16/12/2026)

* DISCLAIMER:
* This code is provided for illustrative purposes only.
* The author assumes no responsibility for any errors, omissions,
* or consequences arising from its use.

* %%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

* Data path to be adapted
global data_path 		"xxx\01_Data"
global graph_path		"xxx\04_Graph"

* First year of the panel (to avoid loading unnecessary data)
global y_start 2000
	
*clears the Results window 
cls 
	
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	* 1. FIRST, IMPORT THE DATA FILE FOR EACH YEAR AND EACH COUNTRY
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	
	* Select the countries to be included in the analysis	
	foreach c in AT BE ES IT PT SK FR {							
		
		* Select the years to be included in the analysis (you can also import all years and restrict the time period latter in the code)
		*********************************************************************************************************************************

		*As each country provides data starting from a different base year, to cover all cases, I have created a loop starting in 2000.					
		foreach y_tp in 2000 2001 2002 2003 2004 2005 2006 2007 2008 2009 2010 2011 2012 2013 2014 2015 2016 2017 2018 2019 2020 2021C 2022 2023  {
			
			* Extract the calendar year (first 4 characters)
				local y = substr("`y_tp'",1,4)			
			* Display progress information 
				display("Step: country `c', year `y'")																			
			* Several updates may have occurred; this loop ensures robustness: Check that only the latest version of the data is in the directory.
				forvalues v=1(1)25 {								
			
			* Check whether a TXT file exists
				cap confirm file "$data_path//00_Source/`c'/C_IBACH_`y_tp'_IBACH1_`c'_`y'1231_`v'.txt"
			
				 * If the file exists (_rc == 0)
					if _rc == 0 {
					
							clear 
							quietly import delimited "$data_path//00_Source/`c'/C_IBACH_`y_tp'_IBACH1_`c'_`y'1231_`v'.txt"								
							destring did, replace force
							*Save dataset (overwrites if already exists)

                            * Select the required variables to minimize file size
							keep did did2 dcountry dyear dnumberempl dsector i0100 dnumbermth dquality dquality_units dquality_employment dquality_positive_values
							save "$data_path//00_Source/C_IBACH_`y'_IBACH1_`c'_`y'", replace
				}
				
				* If the TXT file does NOT exist
				if _rc != 0 {
				}
											
			* Check whether a CSV file exists 
			cap confirm file "$data_path//00_Source/`c'/C_IBACH_`y_tp'_IBACH1_`c'_`y'1231_`v'.csv"
			
				* If the file exists (_rc == 0)
				if _rc == 0 {
					
							clear 
							quietly import delimited "$data_path//00_Source/`c'/C_IBACH_`y_tp'_IBACH1_`c'_`y'1231_`v'.csv", delimiter(tab) varnames(1) 	
							destring did, replace force
							*Save dataset (overwrites if already exists)

                            * Select the required variables to minimize file size
							keep did did2 dcountry dyear dnumberempl dsector i0100 dnumbermth dquality dquality_units dquality_employment dquality_positive_values
							save "$data_path//00_Source/C_IBACH_`y'_IBACH1_`c'_`y'", replace
				}						
				
				* If the CSV file does NOT exist
				if _rc != 0 {
				}			
			}
		}
	}

	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	* 2. CREATION OF A SINGLE CONSOLIDATED FILE
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
		
		* First, one file per country
		*********************************
		
		foreach c in AT BE ES FR IT PT SK {
			
				clear
				
				generate byte __STRANGE_VAR_NAME=1 /* still zero observations here */
									
				foreach y in 2000 2001 2002 2003 2004 2005 2006 2007 2008 2009 2010 2011 2012 2013 2014 2015 2016 2017 2018 2019 2020 2021 2022 2023  {				
						cap confirm file 	"$data_path/00_Source/C_IBACH_`y'_IBACH1_`c'_`y'.dta"
						
						if _rc == 0 {
						quietly	append using  	"$data_path/00_Source/C_IBACH_`y'_IBACH1_`c'_`y'.dta"	, force							
					}
				}
				
				drop __STRANGE_VAR_NAME				
				save "$data_path/00_Source/C_IBACH_`c'_20xx_20yy.dta", replace
			}
	
		* Then a single consolidated file
		********************************* 
		
		use "$data_path/00_Source/C_IBACH_AT_20xx_20yy.dta", clear
		
			* You can import all years and restrict the time period here
			local y $y_start
			keep if dyear>=`y'
			
			
			quietly foreach c in BE ES FR IT PT SK {
				di("`c'")
				append using  	"$data_path/00_Source/C_IBACH_`c'_20xx_20yy.dta"	, force							
				keep if dyear>=`y'
			}
		save "$data_path/00_Source/C_IBACH_YYYY_IBACH1_ALL_final.dta", replace		
						
	**** REMEMBER TO DELETE INTERMEDIATE FILES TO PRESERVE STORAGE SPACE (erase filename.dta) ****
		
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	* 2.2 SBS Data Preparation
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%

	/*Download the country-level statistics file in Excel (.xlsx) format from the Eurostat Structural Business Statistics database*/ 
    /*Import it into Stata, and save it as a Stata (.dta) dataset.*/	
		
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	* 3.  ADAPT THE DATA/CODE TO YOUR NEEDS
	*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
	
	 use "$data_path/00_Source/C_IBACH_YYYY_IBACH1_ALL_final.dta", clear
	
		* Selects fiscal data covering a 12-month fiscal year
		*****************************************************
			keep if dnumbermth==12						
			
		* Selects data from a given year
		*****************************************************
			keep if dyear>= 2000		/* (0 observations deleted) */
			
		* Create a two-digit sector variable
		*****************************************************
			gen dsector_2d=floor(dsector/100)	
			
		* No DID is filled in for Spain, but DID2 contains the identifier
		*****************************************************
			tab dyear	 if dcountry=="ES" &	did==.		
			replace did=did2 if did==. &  dcountry=="ES"
			drop did2
			tab dyear	 if dcountry=="ES" &	did==.
			
			tab dcountry	 if	did==.
			drop if did==.			
					
		* Definition of the panel structure
		****************************************		
			format did %20.0f
			
			egen did_c=group(did dcountry)

    * Examine duplicate observations and apply the treatment best suited to your analytical objectives
			duplicates report did dcountry dyear 
				
			duplicates tag did dcountry dyear , generate(dup)					
			drop if dup>=1						
			xtset did_c dyear			
			
		* Definition of business sectors
		*****************************************
		
			 * Remove firms with undefined sectors 
			 *************************************
			 drop if dsector_2d==0
				 
			 * Define sectors
			 *******************************************
			 gen secteur_en		= "A. Agriculture"			if dsector_2d==1|dsector_2d==2|dsector_2d==3
			 replace secteur_en	= "B. Mining, quarrying"	if (dsector_2d> 3 & dsector_2d < 10)											
			 replace secteur_en	= "C. Manufacturing"		if (dsector_2d> 9 & dsector_2d < 35)											
			 replace secteur_en	= "D. Elec., gas, steam supply"			if (dsector_2d>= 35 & dsector_2d <= 35)											
			 replace secteur_en	= "E. Water supply"			if (dsector_2d>= 36 & dsector_2d <= 39)											
			 replace secteur_en	= "F. Construction"			if (dsector_2d>40 & dsector_2d < 44 )
			 replace secteur_en	= "G. Wholesale, retail trade"			if (dsector_2d>44 & dsector_2d < 48 )
			 replace secteur_en	= "H. Transportation, storage"			if (dsector_2d> 48 & dsector_2d < 54 )
			 replace secteur_en	= "I. Accommodation, food service"			if (dsector_2d> 54 & dsector_2d < 57  )
			 replace secteur_en	= "J. Information and communication"			if (dsector_2d>57 & dsector_2d < 64  )
			 replace secteur_en	= "K. Finance, insurance"	if (dsector_2d>63 & dsector_2d < 67  )
			 replace secteur_en	= "L. Real estate"			if (dsector_2d==68 )
			 replace secteur_en	= "M. Legal, scientific activities"			if (dsector_2d> 68 & dsector_2d < 76)
			 replace secteur_en	= "N. Administrative, support service"			if (dsector_2d>= 77 & dsector_2d<=82)	
			 replace secteur_en	= "O. Public administration, defence"			if (dsector_2d>= 84 & dsector_2d<=84)	
			 replace secteur_en	= "P. Education"			if (dsector_2d>= 85 & dsector_2d<=85)	
			 replace secteur_en	= "Q. Human health"			if (dsector_2d>= 86 & dsector_2d<=88)	
			 replace secteur_en	= "R. Arts, Entertainment"	if (dsector_2d>= 90 & dsector_2d<=93)	
			 replace secteur_en	= "X. Other services"		if dsector_2d>= 94	
			 
			 encode  secteur_en		, gen( secteur_n )	
			 
			 * To simplify filter coding, I create a sector variable consisting of a single letter
			 gen secteur_lettre = substr(secteur_en,1,1)
											
			 drop if secteur_lettre=="K" 					 
			 drop if secteur_en==""		
						
		* Number of observations by country and year
		**********************************************
		preserve
		
			egen tag = tag(dyear dcountry did_c)	
			collapse (sum) tag, by(dyear dcountry)
			rename tag n_firms
			reshape wide n_firms, i(dyear) j(dcountry) string
			
			foreach p in AT BE ES FR IT PT SK {
					replace n_firms`p'=0 if n_firms`p'==.
			}
									
			*drop sum_all
			gen sum_all=n_firmsAT +n_firmsBE +n_firmsES +n_firmsFR +n_firmsIT +n_firmsPT +n_firmsSK
			
			foreach p in AT BE ES FR IT PT SK {
					replace n_firms`p'=. if n_firms`p'==0
			}
		
			scatter n_firmsAT 		 dyear if dyear<2024, c(l) lpattern(l) m(a) lc("dkgreen") mc("dkgreen") ///
				|| scatter n_firmsBE dyear if dyear<2024, c(l) lpattern(_) m(D) lc("255 193 7") mc("255 193 7") ///
				|| scatter n_firmsES dyear if dyear<2024, c(l) lpattern(_-) m(T) lc("55 140 230") mc("55 140 230") ///
				|| scatter n_firmsFR dyear if dyear<2024, c(l) lpattern(_--_#) m(S) lc("235 80 110") mc("235 80 110") ///
				|| scatter n_firmsIT dyear if dyear<2024, c(l) lpattern(longdash_dot) m(+) lc("155 90 200") mc("155 90 200") ///
				|| scatter n_firmsPT dyear if dyear<2024, c(l) lpattern(shortdash) m(x) lc("255 135 60") mc("255 135 60") ///
				|| scatter n_firmsSK dyear if dyear<2024, c(l) lpattern(shortdash_dot) m(A) lc("80 180 100") mc("80 180 100") ///
				|| scatter sum_all 	 dyear if dyear<2024, c(l)  yaxis(2)   lc("70 70 70") mc("70 70 70") /// 
				ttitle("") ///
				ytitle("", orient(horizontal) axis(2)) ///
				/*title("Number of observations (x1,000)")*/ ///
				legend(pos(6) ring(1) col(4) row(2) order (1 "Austria" 2 "Belgium" 3 "Spain" 4 "France" 5 "Italy" 6 "Portugal" 7 "Slovakia" 8 "Total (right scale)") ) ///
				yscale(range(0 3000) axis(2)) ///
				ylabel(0(200000)1000000, axis(1) format(%9.0fc)) ///
				ylabel(0(500000)3000000, axis(2) format(%9.0fc)) 
										
						graph export "$graph_path\01_nb_observations_iBACH.tif", replace
						graph export "$graph_path\01_nb_observations_iBACH.pdf", replace

		restore
		
		*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
		* 				COVERAGE 	& 	REPRESENTATIVENESS
		*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
		
		* To be on the same perimeter for iBACH and SBS: sector B to N
		keep if dsector_2d>3 & dsector_2d<=82
		
		* Cleaning of Belgian data on extreme values in the employment data after 2020
		***************************************************************************************************
		/* Several approaches can be used; users may choose the one that best suits their needs. */
        replace dnumberempl = . if dnumberempl > 50000 & dcountry=="BE"	& dyear>2020
        
		* Cleaning of Spanish data on negative and extreme positive values in the sales data
		***************************************************************************************************
		/* Several approaches can be used; users may choose the one that best suits their needs. */
        keep if dcountry!="ES" | (dcountry=="ES" & dquality=="Y")
		
		* Coverage
		*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%		
		preserve
		
			* Total number of employees by year and country
			bys dcountry dyear: egen sm_nb_empl_by_y_c		=total(dnumberempl)	
			* Total sales by year and country
			bys dcountry dyear: egen sm_sales_by_y_c		=total(i0100)	
			duplicates drop dcountry dyear, force
			drop did
			sort dcountry dyear
			
			* Importing SBS Employment Data
			**********************************************
			
				merge 1:1 dyear dcountry using "$data_path/sbs_200x_2024_employees_level.dta"
				drop _merge
				
				sort dcountry dyear 
				keep dyear dcountry nb_empl_sbs sm_nb_empl_by_y_c sm_sales_by_y_c					
				
				gen share_empl	=sm_nb_empl_by_y_c/nb_empl_sbs							
				replace share_empl=. if share_empl==0
								
				keep if dyear>=2010
				keep if dyear<=2023
											
				scatter share_empl dyear if dcountry=="AT",  c(l) lpattern(l) m(a) lc("dkgreen") mc("dkgreen") ///
				|| 	scatter share_empl dyear if dcountry=="BE", c(l) lpattern(_) m(D) lc("255 193 7") mc("255 193 7") ///
				|| 	scatter share_empl dyear if dcountry=="ES", c(l) lpattern(_-) m(T) lc("55 140 230") mc("55 140 230") ///
				|| 	scatter share_empl dyear if dcountry=="FR", c(l) lpattern(_--_#) m(S) lc("235 80 110") mc("235 80 110") ///
				|| 	scatter share_empl dyear if dcountry=="IT", c(l) lpattern(longdash_dot) m(+) lc("155 90 200") mc("155 90 200") ///
				|| 	scatter share_empl dyear if dcountry=="PT", c(l) lpattern(shortdash) m(x) lc("255 135 60") mc("255 135 60") ///
				|| 	scatter share_empl dyear if dcountry=="SK", c(l) lpattern(shortdash_dot) m(A) lc("80 180 100") mc("80 180 100") ///
				legend(pos(6) ring(1) row(2)  order (1 "Austria" 2 "Belgium" 3 "Spain" 4 "France" 5 "Italy" 6 "Portugal" 7 "Slovakia" )) 	///											
				xline(2020, lcolor(red) lpattern(dash) lwidth(medthick)) ///
				text(1.05 2020 "Break in Eurostat SBS series", place(e) color(red) size(small)) ////
				ysc(r(0 1)) ylabel(0 (.1) 1.2) ///
				xscale(r(2010 2023)) xlabel(2010(1)2023, angle(45)) ///
				ytitle("") ///
				xtitle("") 
				*title("Coverage of employees (iBACH vs. SBS national aggregates") 
							
				graph export "$graph_path/02_iBACH_SBS_nb_employees.pdf", replace						
				graph export "$graph_path/02_iBACH_SBS_nb_employees.tif", replace						
						
			* Import SBS Turnover Data
			***********************************************************
			
				merge 1:1 dyear dcountry using "$data_path/sbs_200x_2024_sales_level.dta"
				drop _merge
				
				sort dcountry dyear 			
				gen share_sales	=(sm_sales_by_y_c/1000)/sales_sbs			
				replace share_sales=. if share_sales==0
				
				keep if dyear>=2010
				keep if dyear<=2023
															
				scatter share_sales dyear if dcountry=="AT",  c(l) lpattern(l) m(a) lc("dkgreen") mc("dkgreen") ///
				|| 	scatter share_sales dyear if dcountry=="BE", c(l) lpattern(_) m(D) lc("255 193 7") mc("255 193 7") ///
				|| 	scatter share_sales dyear if dcountry=="ES", c(l) lpattern(_-) m(T) lc("55 140 230") mc("55 140 230") ///
				|| 	scatter share_sales dyear if dcountry=="FR", c(l) lpattern(_--_#) m(S) lc("235 80 110") mc("235 80 110") ///
				|| 	scatter share_sales dyear if dcountry=="IT", c(l) lpattern(longdash_dot) m(+) lc("155 90 200") mc("155 90 200") ///
				|| 	scatter share_sales dyear if dcountry=="PT", c(l) lpattern(shortdash) m(x) lc("255 135 60") mc("255 135 60") ///
				|| 	scatter share_sales dyear if dcountry=="SK", c(l) lpattern(shortdash_dot) m(A) lc("80 180 100") mc("80 180 100") ///				
				legend(pos(6) ring(1) row(2)  order (1 "Austria" 2 "Belgium" 3 "Spain" 4 "France" 5 "Italy" 6 "Portugal" 7 "Slovakia" )) 	///											
				xline(2020, lcolor(red) lpattern(dash) lwidth(medthick)) ///
				text(1.05 2020 "Break in Eurostat SBS series", place(e) color(red) size(small)) ////
				ysc(r(0 1)) ylabel(0 (.1) 1.2) ///
				xscale(r(2010 2023)) xlabel(2010(1)2023, angle(45)) ///
				ytitle("") ///
				xtitle("")
				*title("Coverage of corporate sales (iBACH vs. SBS national aggregates") 
				
				graph export "$graph_path/03_iBACH_SBS_sales.pdf", replace																
				graph export "$graph_path/03_iBACH_SBS_sales.tif", replace																
			
		restore
		
		* Representativeness 
		*%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%		
			* Distribution by firm size
			****************************
			preserve
			
				gen size=""
				replace size="s_0_9" 	if dnumberempl>=0 & dnumberempl<10
				replace size="s_10_19" 	if dnumberempl>=10 & dnumberempl<50
				replace size="s_20_49" 	if dnumberempl>=20 & dnumberempl<50
				replace size="s_50_249" if dnumberempl>=50 & dnumberempl<250
				replace size="s_250" 	if dnumberempl>=250
				
				keep if dyear == 2023
				keep if secteur_lettre=="C"

				collapse (sum) dnumberempl, by(dcountry size)

				bysort dcountry: egen total_emp = total(dnumberempl)
				gen share = dnumberempl/total_emp
							
				merge 1:1 dcountry size using "$data_path/sbs_2023_distrib_size.dta"
				drop _merge
				rename share ibach
				rename manuf_share_sbs sbs
				
				cap drop size_rank
				gen size_rank="01_s_0_9" 		if size=="s_0_9"
				replace size_rank="02_s_10_19" 	if size=="s_10_19"
				replace size_rank="03_s_20_49" 	if size=="s_20_49"
				replace size_rank="04_s_50_249" if size=="s_50_249"
				replace size_rank="05_s_250" 	if size=="s_250"
				
				foreach c in AT BE ES FR IT PT SK {

					graph bar ibach sbs ///
						if dcountry=="`c'", ///
						over(size_rank, relabel(1 "0 to 9" ///
												2 "10 to 19" ///
												3 "20 to 49" /// 
												4 "50 to 249" ///
												5 "250 and over") /// 
												label(angle(45))) ///
						ytitle("Share of employees") ///
						legend(order(1 "i-BACH" 2 "SBS")) ///
						/*title("`c'") */ ///
						name(g`c', replace)

					graph export "$graph_path/04_distrib_employment_by_firm_size_2023_`c'.tif", replace
					graph export "$graph_path/04_distrib_employment_by_firm_size_2023_`c'.pdf", replace
				}
					

			restore
			
		
			* Distribution by business sector
			**********************************
			preserve

				keep if dyear == 2023

				collapse (sum) dnumberempl, by(dcountry secteur_lettre)

				bysort dcountry: egen total_emp = total(dnumberempl)
				gen share = dnumberempl/total_emp

				merge 1:1 dcountry secteur_lettre using "$data_path/sbs_2023_distrib_sector.dta"
				drop _merge
				
				rename share ibach
				rename share_empl_sbs sbs
				
				foreach c in AT BE ES FR IT PT SK {

					graph bar ibach sbs ///
						if dcountry=="`c'", ///
						over(secteur_lettre, /*sort(1)*/ /*descending*/ label(angle(45))) ///
						ytitle("Sectoral share of employees") ///
						legend(order(1 "i-BACH" 2 "SBS")) ///
						/*title("`c'")*/ ///
						name(g`c', replace) ///
						note("B: Mining; C: Manufacturing; D: Electricity & gas; E: Water & waste; F: Construction;" ///
						 "G: Trade; H: Transportation & storage; I: Accommodation & food; J: Information & communication;" ///
						 "L: Real estate; M: Professional, scientific & technical; N: Administrative & support services", ///
						 size(small))

					graph export "$graph_path/04_distrib_employment_by_sector_2023_`c'.tif", replace
					graph export "$graph_path/04_distrib_employment_by_sector_2023_`c'.pdf", replace
				}
			
			restore