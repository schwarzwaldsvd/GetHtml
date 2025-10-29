# References
# https://makemychance.com/powershell-parsing-html/
# https://stackoverflow.com/questions/16575419/powershell-retrieve-json-object-by-field-value
# https://qawithexperts.com/article/javascript/nested-and-complex-json-examples/446

# Creating a list of series
$lstSeries = New-Object System.Collections.ArrayList
$lstBooks = New-Object System.Collections.ArrayList
$lstTags = New-Object System.Collections.ArrayList

# region Classes
Class Series {
	[Int]$Id
	[String]$Title
	[Int]$BooksQ
	[String]$Path
	[String]$Description
}

Class Book {
	[Int]$BId
	[Int]$SeriesId
	[String]$Series
	[String]$Title
	[Int]$PagesQ
	[String]$Path
	[String]$ThumbnailUrl
	[String]$Description
	[String]$Authors
	[String]$Illustrators
	[Int]$Year
	[String]$Publisher
}
# endregion Classes

# region Functions
function Initialize {
	try {

		$IsWindows = ((Get-CimInstance -Class Win32_OperatingSystem).Caption -Match "Windows")	
	} catch {
		Write-Host "Error identifying linux: $_"
		$IsWindows = $false
	}
	$global:IsWindows = $IsWindows
	
	try {
		$global:Config = $null
		$global:SleepSeconds = 20
		$global:CurrPpath = Get-Location
		$global:ConfigFileName = 'config.json'
		# input manually, to be automated to load from param/JSON
		$global:PathToStart = "/biblioteka/series/1"
		$global:bSlash = [IO.Path]::DirectorySeparatorChar #'\' to check on linux and consolidate
		$global:fSlash = '/'
		$global:CacheFolderPath = ''
		$global:WPageFileNameExtension = '.html'
		$global:ThePage = $null
		$global:PageUri = ''
		$global:RelativeId = 0 # can be modified from the code
		$global:PageSource = $null # HtmlPageObject

		
		if ($global:IsWindows) {
			$global:ConfigFileFullName = "$global:CurrPpath$global:bSlash$global:ConfigFileName"
		} else {
			$global:ConfigFileFullName = "$global:CurrPpath$global:fSlash$global:ConfigFileName"
		}
		
		$global:PathToStartIdSpecific = ''
		$global:LocalFolderToCreate = ''
		$global:LocalFileNameToDownload = ''
		$global:Success = $true
	
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function CheckCreate
# Checks if a file or folder exists, if it does not exist then it creates the full folder structure for folder, 
# for file it creates an empty file.
# params:	$ntity -> 'file' or 'folder'
#					$path -> the full path to file or folder to be created
#					$name -> valid only for 'file', checks for file and creates the empty file if it does not exist.
{

	param([String]$entity, [String]$path, [String]$name = '')

	try {
		
		switch ($entity) {
					'file' 	{ 
						"Check file '{0}'" -f ($path+[IO.Path]::DirectorySeparatorChar+$name)
						if (-not(Test-Path -Path ($path+[IO.Path]::DirectorySeparatorChar+$name))) {
							New-Item -ItemType File -Path $path -Name $name
							"File '{0}' has been created" -f ($path+[IO.Path]::DirectorySeparatorChar+$name)
						} 
					}
					'folder' 	{ 
						"check folder '{0}'" -f $path
						if (-not(Test-Path -Path $path)) {
							$null = New-Item -ItemType Directory -Path $path -Force
							"Folder '{0}' has been created" -f $path
						} 
					}
					default 	{ "Specify an entity to be created" }
		}
		$global:Success = $true
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function CheckDownload
# Checks if a file exists in the download folder, if it does not exist then it downloads it, 
# params:	$remoteResource -> URI of the web page/ html file to download
#					$localFile -> the full path to file to be downloaded
#					$type -> optional. type of the file to be downloaded, if not provided then defaults to html
{
	param([String]$remoteResource, [String]$localFile, [String]$type = "html")
	try {
		
		If (-not(Test-Path -Path $localFile)) {
			# to correct the logic
			# Fetch HTML content from a website
			#"Filename '{1}' does not contain point {0}: " -f (-not($localFile.Contains('.'))), $localFile
			if (-not($localFile.Contains('.'))) {
				$localFile = $localFile + "." + $type
			}
			(Invoke-WebRequest -URI $remoteResource -UseBasicParsing).Content > $localFile
			"Downloaded file '{0}', wait {1} seconds." -f $localFile, $global:SleepSeconds
			Start-Sleep -Seconds $global:SleepSeconds
		} else {
			"File '{0}' is already present locally" -f $localFile
		}
		
		$global:Success = $true
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function LoadConfigs {
	CheckCreate 'file' $global:CurrPpath $global:ConfigFileName

	# old goofy logic -->
	
	try {
		$global:Config = Get-Content -Path $global:ConfigFileFullName | ConvertFrom-Json
		if ($global:IsWindows) {
			$global:CacheFolderPath = "$global:CurrPpath$bSlash"+$global:Config.cacheFolder
		} else {
			$global:CacheFolderPath = "$global:CurrPpath$fSlash"+$global:Config.cacheFolder
		}
		
		# elaborate path, folder, id, uri logic
		"PathToStart.0[-1]: {0}" -f $global:PathToStart[-1]
		"PathToStart {0}" -f $global:PathToStart
		$PageId = Split-Path $global:PathToStart -Leaf
		$global:RelativeId = Split-Path $global:PathToStart -Leaf
		"PageId: {0}" -f $PageId
		"RelativeId.0: {0}" -f $global:RelativeId
		$isFirstScenario = (($global:PathToStart[-1] -eq $global:fSlash) `
													-or ($global:PathToStart[-1] -eq '0') `
													-or (-not($PageId -match '^\d+$'))
												)
		"Identified first scenario {0} " -f $isFirstScenario
		
		if($isFirstScenario) {
			'--> IdZero - 1st scenario' 
			$PageId = 0
			$global:RelativeId = 0
			
			# adjust $global:PathToStart to match config.json => /path/series/
			switch ($global:PathToStart[-1]) {
				'0' 						{ $global:PathToStart = ($global:PathToStart -replace "0", "" )}
				$global:fSlash	{ $global:PathToStart = $global:PathToStart }
				default { $global:PathToStart = $global:PathToStart + $global:fSlash }
			}
			$global:PathToStartIdSpecific = $global:PathToStart
			" Adjusted PathToStart: {0}" -f $global:PathToStart
			" PathToStartIdSpecific: {0}" -f $global:PathToStartIdSpecific
			$global:ThePage = $config.wpages | where { $_.path -eq $global:PathToStart }
			$global:PageUri = $config.scheme+'://'+$config.rhost+$global:ThePage.path
			$global:PageUri = $global:PageUri + $global:RelativeId
			$global:LocalFolderToCreate = $global:CacheFolderPath + ($global:PathToStart -replace $global:fSlash, $global:bSlash)
			" LocalFolderToCreate: {0}" -f $global:LocalFolderToCreate 
			
		} else {
			'--> IdSpecific - 2nd scenario' 
			# PageId and RelativeId are identified
			# adjust $global:PathToStart to match config.json => /path/series/*
			$global:PathToStartIdSpecific = $global:PathToStart
			$global:PathToStart = ($global:PathToStart -replace $PageId, "*" )
			" Adjusted PathToStart: {0}" -f $global:PathToStart
			" Adjusted PathToStartIdSpecific: {0}" -f $global:PathToStartIdSpecific
			$global:ThePage = $config.wpages | where { $_.path -eq $global:PathToStart }
			$global:PageUri = $config.scheme+'://'+$config.rhost+$global:PathToStartIdSpecific
			$global:LocalFolderToCreate = $global:CacheFolderPath + ($global:PathToStart -replace $global:fSlash, $global:bSlash)
			$global:LocalFolderToCreate = ($global:LocalFolderToCreate -replace "\*", "")
			" LocalFolderToCreate: {0}" -f $global:LocalFolderToCreate 
		}
		
		" PageUri: {0}" -f $global:PageUri
		" ThePage.path: {0}" -f $global:ThePage.path
		
		if ($global:IsWindows) {
			#$global:LocalFolderToCreate = $global:CacheFolderPath + ($global:ThePage.path -replace $global:fSlash, $global:bSlash)
			#$global:LocalFolderToCreate = $global:CacheFolderPath + ($global:PathToStartIdSpecific -replace $global:fSlash, $global:bSlash)
			
		} else {
			#$global:LocalFolderToCreate = $global:CacheFolderPath + $global:ThePage.path
			#$global:LocalFolderToCreate = $global:CacheFolderPath + $global:PathToStartIdSpecific
		}

		$global:LocalFileNameToDownload = $global:LocalFolderToCreate + $global:RelativeId + $global:WPageFileNameExtension
		" LocalFileNameToDownload: {0}" -f $global:LocalFileNameToDownload


		$global:Success = $true
		'LoadConfigs completed'
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function ParsePage {
	try {
		$global:PageSource = Get-Content -Path $global:LocalFileNameToDownload -Raw;
		"{0} ... loaded" -f $global:LocalFileNameToDownload
		
		switch ($global:ThePage.path) {
				'/biblioteka/series/' 	{ ParseSeries }
				'/biblioteka/series/*' 	{ ParseOneSeries }
				'/biblioteka/tag/' 			{ ParseTag }
				'/biblioteka/book/' 		{ ParseBook }
				default 	{ "ThePage.path not set" }
		}
		$global:Success = $true
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function ParseSeries {
	#$html = New-Object -ComObject "HTMLFile"
	#$html.IHTMLDocument2_write($source)
	#$html.all.tags("DIV") | % innerText > "series-$global:RelativeId.txt"
	"Parse Series begin: {0}" -f $global:ThePage.path
	$title = $global:PageSource | Select-String -Pattern $global:ThePage.regex.title | 
						ForEach-Object { $_.Matches.Groups[1].Value }

	"{2} : {0}{1}" -f $global:ThePage.path, $global:RelativeId, $title
		
	$content = $global:PageSource | Select-String -Pattern $global.ThePage.regex.content | 
							ForEach-Object { $_.Matches.Groups[1].Value }
	
	$html = New-Object -ComObject "HTMLFile"
	$html.IHTMLDocument2_write($content)
	#$html.all.tags("td") | % innerText
	#$parsedHtml = $html | Select-Xml -XPath '//h1' | ForEach-Object { $_.Node.InnerText }
	#$parsedHtm
	
	$cellNo = 0
	$rowNo = 0
	$rows = $html.getElementsByTagName("tr")
	
	foreach ($row in $rows) {
		# skip parsing the header, which is the first row
		if($rowNo -gt 0) {
			$cells = $row.getElementsByTagName("td")
		}
		
		$sId = 0
		$sTitle = ''
		$sPath = ''
		$sBooksQ = 0
		$sDescription = ''
		foreach ($cell in $cells) {
			# we have the link in the first cell of the row
			if($cellNo -eq 0){
				$sPath = ($cell.getElementsByTagName('a') | Select-Object -Expand href) -Replace 'about:', ''
				$sId = Split-Path $sPath -Leaf
				$sTitle = $cell.innerText
			} 
			if($cellNo -eq 1) {
				$sBooksQ = $cell.innerText
			}
			else {
				$sDescription = $cell.innerText
			}
			
			$cellNo += 1
		}
		
		# add series to series list
		
		#("{0}; {1}; {2}; {3}; {4}" -f $sId, $sTitle, $sBooksQ, $sPath, $sDescription) | Add-Content -Path "series-0.txt"
		#("{0}; {2}; {3}; {1} : {4}" -f $sId, $sTitle, $sBooksQ, $sPath, $sDescription) | Out-File -FilePath "series-0.txt" -Append
		#("{0}; {2}; {3}; {1} : {4}" -f $sId, $sTitle, $sBooksQ, $sPath, $sDescription) 
		
		# skip if empty fields
		if (-not (($sId -eq 0 ) -and ($sTitle -eq ""))) {
			$lstSeries.Add([Series]@{
					Id = $sId
					Title = $sTitle
					BooksQ = $sBooksQ
					Path = $sPath
					Description = $sDescription
				}
			)
		}
		
		$cellNo = 0
		$rowNo += 1
	}

	$lstSeries | Sort-Object -Property Id | ConvertTo-Json > ("Obj{0}{1}.json" -f ($global:ThePage.path -replace $global:fSlash, '-'), $global:RelativeId)
}

function ParseOneSeries {
	
	$sTitle = $global:PageSource | Select-String -Pattern $global:ThePage.regex.title | 
						ForEach-Object { $_.Matches.Groups[1].Value }

	"Parse Series {1} begin: {0} | {2}" -f $global:PathToStartIdSpecific, $global:RelativeId, $sTitle
			
	$content = $global:PageSource | Select-String -Pattern $global:ThePage.regex.content | 
							ForEach-Object { $_.Matches.Groups[1].Value }
	
	$html = New-Object -ComObject "HTMLFile"
	$html.IHTMLDocument2_write($content)
	
	$cellNo = 0
	$rowNo = 1
	$rows = $html.getElementsByTagName("a")
	$bPaths = ($html.getElementsByTagName('a') | Select-Object -Expand pathname)
	$bTitles = ($html.getElementsByTagName('b') | Select-Object -Expand innerText)
	$bDescriptions = ($html.getElementsByTagName('a') | Select-Object -Expand outerText)
	$bDescriptionsHtml = ($html.getElementsByTagName('a') | Select-Object -Expand outerHTML)
	$bThumbs = ($html.getElementsByTagName('img') | Select-Object -Expand src)

	try {
		foreach ($row in $rows) {
			#"#{0}." -f $rowNo
			$bPath = $bPaths[$cellNo]
			#$bPath
			$bTitle = $bTitles[$cellNo]
			#$bTitle
			$bDescription = ($bDescriptions[$cellNo] -replace $bTitle, "").Trim()
			#$bDescription
			$bThumb = $bThumbs[$cellNo]
			#$bThumb
			
			$bId = Split-Path $bPath -Leaf
			#$bId
			#$bDescriptionsHtml[$cellNo]
			$bAuthors = $bDescriptionsHtml[$cellNo] | Select-String -Pattern $global:ThePage.regex.authors | 
							ForEach-Object { $_.Matches.Groups[0].Value }
			$bAuthors = ((($bAuthors -replace "</B><BR>", "") -replace "//", '') | Out-String).Trim()
			#$global:ThePage.regex.illustrators
			$bIllustrators = $bDescriptionsHtml[$cellNo] | Select-String -Pattern $global:ThePage.regex.illustrators | 
							ForEach-Object { $_.Matches.Groups[0].Value }
			$bIllustrators = ((($bIllustrators -replace " // ", "") -replace "<BR>", '') | Out-String).Trim()
			
			$bPagesQ = ($bDescriptionsHtml[$cellNo] | Select-String -Pattern $global:ThePage.regex.pageQ | 
							ForEach-Object { $_.Matches.Groups[0].Value }) | Select-String -Pattern $global:ThePage.regex.int | 
							ForEach-Object { $_.Matches.Groups[0].Value }
			#$bPagesQ
			#$bPagesQ = $bPagesQ | Select-String -Pattern $global:ThePage.regex.int | 
			#				ForEach-Object { $_.Matches.Groups[0].Value }

			$bYear = ($bDescriptionsHtml[$cellNo] | Select-String -Pattern $global:ThePage.regex.year | 
							ForEach-Object { $_.Matches.Groups[0].Value }) | Select-String -Pattern $global:ThePage.regex.int |
							ForEach-Object { $_.Matches.Groups[0].Value }

			if ($bPath.Contains('book')){
				$lstBooks.Add([Book]@{
							BId = $bId
							SeriesId = $global:RelativeId
							Series = $sTitle
							Path = $bPath
							Title = $bTitle
							ThumbnailUrl = $bThumb
							Description = $bDescription
							Authors = $bAuthors
							Illustrators = $bIllustrators
							PagesQ = [Convert]::ToInt32($bPagesQ)
							Year = [Convert]::ToInt32($bYear)
						})
			}
			#@echo off
			#$outerHtml = $row.outerHtml
			#($outerHtml.getElementsByTagName('a') | Select-Object -Expand href) -Replace 'about:', ''
			$cellNo += 1
			$rowNo += 1
		}
		$lstBooks | Sort-Object -Property BId | ConvertTo-Json > ("Obj{0}.json" -f ($global:PathToStartIdSpecific -replace $global:fSlash, '-'))
		$global:Success = $true
	} catch {
		Write-Host "An error occurred: $_"
		$global:Success = $false
	}
}

function ParseTag {
	"TODO ParseTag"
}

function ParseBook {
	"TODO ParseBook"
}
# endregion Functions

# region Main

Initialize
"Initialize success: {0}" -f $global:Success

if ($global:Success -eq $true) {
	LoadConfigs
	"LoadConfigs success: {0}" -f $global:Success
}

if ($global:Success) {
	CheckCreate 'folder' $global:LocalFolderToCreate
}

if ($global:Success) {
	CheckDownload $global:PageUri $global:LocalFileNameToDownload
	"Download success: {0}" -f $global:Success
}
if ($global:Success) {
	ParsePage
	"ParsePage success: {0}" -f $global:Success
}

if (-not($global:Success)) {
	"Failed to parse PageUri: '{0}' " -f $global:PageUri
}
# endregion Main