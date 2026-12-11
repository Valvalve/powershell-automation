#Email templates to add to drafts for TEAM!!!!

#WEEKDAY TEMPLATES - THIS IS ONLY RUN FOR MONDAY TO FRIDAY AND AUTO SETS DATE TO MONDAY IF DAY IS FRIDAY
$businessDaysTemplates = @("exmaple 1 xx/xx/xxxx",
    "toy email **/**/****"
    )

#EVERDAY TEMPLATES - THIS RUNS EVERYDAY SETTING THE TOMMOROWS DATE
$everydayTemplates = @(
    "Play email **/**/****"
)

#THE FOLDER WHERE IT WILL TRY SEARCH THE SCRIPTS, DO NOT CHANGE!
$searchDirectory = "USER DIRECTORY CHANGE ME!!!!!"

#NO NEED TO CHANGE, THIS COVERS MOST DATE SUBJECT TYPES
$dateString = "xx/xx/xxxx", "dd/mm/yyyy", "DD/MM/YYYY", "XX/XX/XXXX", "**/**/****"

#==========================================================================================================
function Main{
    #Finds location of emails
    $businessDayPaths = FetchEmailPath $searchDirectory $businessDaysTemplates
    $everydayPaths = FetchEmailPath $searchDirectory $everydayTemplates

    $businessDate = SetMonday
    $everydayDate = SetTomorrowsDate

    AddEmailToDraft $businessDayPaths $businessDate
    AddEmailToDraft $everydayPaths $everydayDate
}

#Function which seearches list of emails and finds where they are located.
function FetchEmailPath { 
    param(
        $Directory, 
        $TemplateList 
    )

    if (-not (Test-Path $Directory)) {
        Write-Host "Email Template folder not found." -ForegroundColor Red
        return
    }

    $tempEmailList = Get-ChildItem -Path $Directory -Filter "*.oft"
    #Create an empty list to be populate with the email template paths
    $emailPaths = @()
    #For loop for comapring template draft email list with directory and uses flag logic to output erros if an email is not found.
    for ($i = 0; $i -lt $TemplateList.Length; $i++){
        $foundFlag = $false
        for ($j = 0; $j -lt $tempEmailList.Length; $j++) {
            #If match store the email paths to emailPath array.
            if ($TemplateList[$i] -eq $tempEmailList[$j].Name) {
                $emailPaths += $tempEmailList[$j].FullName
                $foundFlag = $true
            }
        }   
        if (-not $foundFlag) {
            Write-Host "[ERROR] Template '$($TemplateList[$i])' was not found under '$Directory'." -ForegroundColor Red
        }
    }
    return @($emailPaths)
}

#Simple function that sets tomorrows date
function SetTomorrowsDate {
    $today = Get-Date
    $tomorrowsDate = $today.AddDays(1).ToString("dd/MM/yyyy")
    return $tomorrowsDate
}

#Simple function that sets to following monday.
function SetMonday { 
    $today = Get-Date
    $weekday = (Get-Date).DayOfWeek #Evaluate this expression first, then use the result. 1. Run Get-Date 2. Get DateTime object 3. Read DayOfWeek property
    #$weekday = "Friday"
    if ($weekday -eq "Friday") { #CHANGE ME TO FRIDAY!!!!!!!!!!!!!!!!!!!!!!!!!!!!!######################################
        $setDate = $today.AddDays(3).ToString("dd/MM/yyyy")
    }elseif ($weekday -eq "Saturday") {
        $setDate = $today.AddDays(2).ToString("dd/MM/yyyy")
    }else {
        $setDate = $today.AddDays(1).ToString("dd/MM/yyyy")
    }
    return $setDate
}

function AddEmailToDraft {
    param(
        $emailPaths,
        $setDate
    )
    #Create Outlook 365 Application instance (Creates an outlook object which we can access programmatically.)
    $Outlook = New-Object -ComObject Outlook.Application
    $mailbox = $Outlook.Session.Folders.Item("MAIL BOX CHANGE ME !!!!!!!!!!!!!!!")
    $draftsFolder = $mailbox.Folders.Item("Drafts")
    foreach ($emailPath in $emailPaths){
        $templateCopy = $Outlook.CreateItemFromTemplate($emailPath)
        for ($i = 0; $i -lt $dateString.Length; $i++){
            if ($templateCopy.subject.Contains($dateString[$i])){
                $newSubject = $templateCopy.subject.Replace($dateString[$i], $setDate)

                $existingDraft = $false

                foreach ($draft in $draftsFolder.Items) {
                    if ($draft.Subject -eq $newSubject) {
                        $existingDraft = $true
                        break
                    }
                }

                if ($existingDraft) {
                    Write-Host "[SKIPPED] Draft already exists: $newSubject" -ForegroundColor Yellow
                    continue
                }

                
                $templateCopy.subject = $newSubject
                Write-Host $templateCopy.Subject - -ForegroundColor Green
                $templateCopy.Save() #saves to draft
                break
            }
        }
    }
}

#Calling Main ie running script

Clear-Host

Write-Host @"

 PRINT IMAGES, WAS COMPANY LOGO!!!

                 Made by Kevin Santos

"@ -ForegroundColor Cyan

Main

Write-Host "`nScript completed successfully." -ForegroundColor Green

Start-Sleep -Seconds 15

exit
#41 75 74 68 6F 72 3A 20 4B 65 76 69 6E 20 53 61 6E 74 6F 73

#$templateCopy | Get-Member VERY USEFUL TO TELL YOU WHAT $templateCopy CAN DO!
#xxx.GetType() shows methods
#debug code to see paths
#$emailPaths



