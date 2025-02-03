Welcome to the Gaithersburg City Address Report wiki!

## RELEASE TODO
* test ImportRecord
* update version number in XLSM
* ensure APIKey is not exposed
* send latest version with APIKey pasted in
* make a copy on google drive

## TODO:
* add expense percentage formulas
* document RX name duplication fixes
* 5000 record limit/month
* merge zip code columns

## FAILING TESTS/ERRATA
Rubberduck runs tests in random order I believe so when tests are run in a certain order they fail with COM exception due to a bug in one of the test setup/cleanup code I think.
Hard to reproduce:
* The following tests failed after COM exception so the bug is probably not in these tests: testCounty, testHandcorrected, testSort, testOverwrite, testUserMove
* Run TestFormatAddress, TestIsAutocorrected, TestMergeRecord, and TestVisitJson, then run and fail TextRxRecord due to compile error and run TestAllAddresses. Resulted in COM exception

Rare error on parsing Google validation output:
{"result":{
	"verdict":{
		"inputGranularity":"PREMISE",
		"validationGranularity":"PREMISE",
		"geocodeGranularity":"PREMISE",
		"addressComplete":true,
		"hasInferredComponents":true
	},
	"address":{
		"formattedAddress":"2 Gentle Court, Montgomery Village, MD 20886-1205, USA",
		"postalAddress":{
			"regionCode":"US",
			"languageCode":"en",
			"postalCode":"20886-1205",
			"administrativeArea":"MD",
			"locality":"Montgomery Village",
			"addressLines":["2 Gentle Ct"]
		},
		"addressComponents":[
			{
				"componentName":{
					"text":"2"
				},
				"componentType":"street_number",
				"confirmationLevel":"CONFIRMED"
			},
			{
				"componentName":{
					"text":"Gentle Court",
					"languageCode":"en"
				},
				"componentType":"route",
				"confirmationLevel":"CONFIRMED"
			},
			{
				"componentName":{
					"text":"Montgomery Village",
					"languageCode":"en"
				},
				"componentType":"locality",
				"confirmationLevel":"CONFIRMED"
			},
			{
				"componentName":{
					"text":"MD",
					"languageCode":"en"
				},
				"componentType":"administrative_area_level_1",
				"confirmationLevel":"CONFIRMED"
			},
			{
				"componentName":{
					"text":"20886"
				},
				"componentType":"postal_code"


## v3 Runtime measurements
* < 7 minutes for adding 7200 records
* validating 900 addresses in 4 minutes
* 5000 record limit/month, see [monthly charges](https://developers.google.com/maps/billing-and-pricing/faq?utm_medium=MSA&utm_source=Customer_MSA&utm_campaign=Jan_25&utm_content=FAQ&utm_term=Reminder#monthly-credit). Using Address Validation Request under Places Pro
* Gaithersburg HELP uses about 400 addresses/month, Seneca Creek about 900 addresses/month
* $57 / 3100 records for Google Address Validation API

## POTENTIAL REWRITES/REFACTORS
EXTRA TODO?
* rewrite to sort columns by alphabetical order?
* report errors in extra addresses
* add extra addresses to difficult addresses/test case
* Ask for corrected files, program in corrections
* Quarters can be its own Class for RecordTuple and RxRecord and Record computeTotal fns
* review all NOTE/TODO comments

README extras?:
* google cloud console set api limit
* autocorrected doesn't show corrected cities but it will show corrected zip codes, which should account for same address different city like 15119 Frederick Rd

Using Google Docs TODO:
* From Diane data estimate: 35000 visits/year * 20 data cells = 7% of 10 million
* Tab for pasting all visit data, all Rx data
* Separate db containing validated and raw addresses and guest IDs only
* Calculate totals should separate view from function so you can integration test the function directly 
 separate DB sheet with dates, service, rx, guest ID
* DB object containing list of Client objects, with load and write out, updateClient. Static directWrite. Object.seal() on initialization? Or just use classes. Also a compare function for integration testing. 
* for query sql unit testing, just do direct JSON comparison
* run console.log(JSON.stringify(SpreadsheetApp.getActiveSheet().getRange("A2:T10").getValues())) to get JSON string for comparison
* integration test: run all functions in array ForEach, load Input JSON to DB, run function,  then ClearSheets https://stackoverflow.com/questions/4908378/javascript-array-of-functions
* write integration tests for QUERIES
* save API key using apps script properties
* Ctrl Alt Shift 1 [https://developers.google.com/apps-script/guides/sheets/macros](https://developers.google.com/apps-script/guides/sheets/macros?authuser=0)
* Protect all sheets
* update docs: changes: input fields, don't need to click "Generate final report" 

Address validation TODO
* Guess letter after street number
* attempt unit number letter switching like 425C N Frederick Ave Apt 1, etc.?
* extract difficult addresses from handcorrected and soxbox tests
* does different zip code give better results?? 150 chevy chase st unt 102, gaithersburg, md, 20877 gives better results than 20878. not giving zip code for 362 w deer park dr, gaithersburg, md, 20878 gives better results than 20877
* not giving zip code and city will return correct city (1205 Red Pepper Ct Gaithersburg returns Gaithersburg instead of Germantown)
* If DPVConfirmation is not Y, check if Google supplied CONFIRMED fields (600 Frederick Av)
* get list of streets from Gaithersburg, Word spellcheck all street names and types before sending to google. List closest street name in a dropdown? or textbox? Only ask for user check if flagged as misspelling?
* validate city also for county totals differentiation
* correct possible in city as Not In City
* Also returns 497 Quince Orchard Rd # Motel # 6 when given Motel 6

Refactoring TODO:
* QueryStorm: https://querystorm.com/
* mongodb server less, power query
* instead of separate dictionaries, use record.UpdateAddress function which performs this check and sets a flag for autocorrected or not, print all addresses with flags, power query on other sheets https://stackoverflow.com/questions/51386600/how-to-automate-a-power-query-in-vba 
* firebase + google sheets apps script? Index services, quarters of visit list per record. Node hunspell? Keikai? https://stackoverflow.com/questions/75506698/how-to-validate-addresses-in-google-sheets https://address.onlee.xyz/
* data input most general: Visit Date, Client ID, name, address, unit with num, city, state, zip, additional columns accumulated as JSON. additional columns
https://www.mrexcel.com/board/threads/autocorrect-or-suggest-correction-vba-misspell.1032438/ 
https://www.herongyang.com/Unicode/Notepad-Save-File-in-Unicode.html
https://forum.ozgrid.com/forum/index.php?thread/100556-add-new-word-to-custom-dic-current-custom-dictionary-using-vba/
https://www.msofficeforums.com/word/42933-way-add-large-list-words-into-spell.html
https://learn.microsoft.com/en-us/office/vba/api/excel.validation.incelldropdown

AUTOMATIC IMPORT INTO PantrySoft/Food Bank manager:
[Ui.vision](http://ui.vision/) todo?
* [ui.vision](http://ui.vision/) rpa json export https://forum.ui.vision/t/how-to-transfer-visual-ui-testing-macros-to-another-machine/5043/6

Katalon TODO?
* click the suite folder, not the test to view the test commands
* run one example just scraping data, not actually writing to form, to see if it will fix the right addresses
* changing active tab actually does work, but kinda sketchy
* katalon correction - check to not override discarded raw with blank fields? this shouldn't happen, but just in case. backup and save original values to CSV. https://docs.katalon.com/docs/katalon-platform/plugins-and-add-ons/katalon-recorder-extension/get-your-job-done/automate-scenarios/how-to-extract-and-write-data-in-a-test-case-with-katalon-recorder. check audit trail in soxbox