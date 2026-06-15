# Create-SharePointLists.ps1
# Creates two SharePoint lists: Rooms and Meetings, required for the BookingCalendar SPFx web part.
# Requires: PnP.PowerShell module (v3+)
#   Install-Module PnP.PowerShell -Scope CurrentUser
#
# Usage:
#   .\Create-SharePointLists.ps1 -SiteUrl "https://yourtenant.sharepoint.com/sites/yoursite" `
#                                -ClientId "<your-app-client-id>" `
#                                -Tenant "yourtenant.onmicrosoft.com" `
#                                -CertificatePath "C:\path\to\cert.pfx"
#
# The app registration must have Sites.FullControl.All application permission on SharePoint.
# See: https://pnp.github.io/powershell/articles/registerapplication.html

param(
    [Parameter(Mandatory = $true)]
    [string]$SiteUrl,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [string]$Tenant,

    [Parameter(Mandatory = $true)]
    [string]$CertificatePath
)

# Connect to SharePoint
Write-Host "Connecting to SharePoint site: $SiteUrl" -ForegroundColor Cyan
Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Tenant $Tenant -CertificatePath $CertificatePath

# -----------------------------------------------
# List 1: Rooms
# -----------------------------------------------
Write-Host "`nCreating 'Rooms' list..." -ForegroundColor Yellow

$roomsListName = "Rooms"

# Check if list already exists
$existingRooms = Get-PnPList -Identity $roomsListName -ErrorAction SilentlyContinue
if ($existingRooms) {
    Write-Host "  List '$roomsListName' already exists. Skipping creation." -ForegroundColor DarkYellow
} else {
    New-PnPList -Title $roomsListName -Template GenericList -OnQuickLaunch

    # Add columns to Rooms list
    Add-PnPField -List $roomsListName -DisplayName "Capacity"       -InternalName "Capacity"       -Type Number   -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Location"       -InternalName "Location"       -Type Text     -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Floor"          -InternalName "Floor"          -Type Text     -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Has Projector"  -InternalName "HasProjector"   -Type Boolean  -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Has Video Call" -InternalName "HasVideoCall"   -Type Boolean  -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Color"          -InternalName "Color"          -Type Text     -AddToDefaultView
    Add-PnPField -List $roomsListName -DisplayName "Notes"          -InternalName "Notes"          -Type Note     -AddToDefaultView

    Write-Host "  'Rooms' list created successfully." -ForegroundColor Green

    # Add sample rooms
    $sampleRooms = @(
        @{ Title="Apollo";  Capacity=10; Location="Building A"; Floor="1"; HasProjector=$true;  HasVideoCall=$true;  Color="#2196F3"; Notes="Large conference room with whiteboard" },
        @{ Title="Athena";  Capacity=6;  Location="Building A"; Floor="2"; HasProjector=$true;  HasVideoCall=$false; Color="#4CAF50"; Notes="Mid-size meeting room" },
        @{ Title="Mercury"; Capacity=4;  Location="Building B"; Floor="1"; HasProjector=$false; HasVideoCall=$true;  Color="#F44336"; Notes="Small huddle room" },
        @{ Title="Orion";   Capacity=20; Location="Building B"; Floor="3"; HasProjector=$true;  HasVideoCall=$true;  Color="#9C27B0"; Notes="Large boardroom with full AV setup" },
        @{ Title="Zenith";  Capacity=8;  Location="Building C"; Floor="2"; HasProjector=$false; HasVideoCall=$true;  Color="#FF9800"; Notes="Quiet interview room" }
    )
    foreach ($room in $sampleRooms) {
        Add-PnPListItem -List $roomsListName -Values $room | Out-Null
        Write-Host "  Added room: $($room.Title)" -ForegroundColor DarkGreen
    }
}

# -----------------------------------------------
# List 2: Meetings
# -----------------------------------------------
Write-Host "`nCreating 'Meetings' list..." -ForegroundColor Yellow

$meetingsListName = "Meetings"

# Check if list already exists
$existingMeetings = Get-PnPList -Identity $meetingsListName -ErrorAction SilentlyContinue
if ($existingMeetings) {
    Write-Host "  List '$meetingsListName' already exists. Skipping creation." -ForegroundColor DarkYellow
} else {
    New-PnPList -Title $meetingsListName -Template GenericList -OnQuickLaunch

    # Add columns to Meetings list
    Add-PnPField -List $meetingsListName -DisplayName "Start Date"            -InternalName "StartDate"            -Type DateTime -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "End Date"              -InternalName "EndDate"              -Type DateTime -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Organizer"             -InternalName "Organizer"            -Type User     -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Attendees"             -InternalName "Attendees"            -Type User     -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Description"           -InternalName "Description"          -Type Note     -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Interviewee ID"         -InternalName "IntervieweeID"        -Type Text     -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Interviewee First Name" -InternalName "IntervieweeFirstName" -Type Text     -AddToDefaultView
    Add-PnPField -List $meetingsListName -DisplayName "Interviewee Last Name"  -InternalName "IntervieweeLastName"  -Type Text     -AddToDefaultView

    # Meeting Type choice column
    Add-PnPField -List $meetingsListName -DisplayName "Meeting Type" -InternalName "MeetingType" -Type Choice -AddToDefaultView
    Set-PnPField -List $meetingsListName -Identity "MeetingType" -Values @{
        Choices      = [string[]]@("Room Booking", "Interview")
        DefaultValue = "Room Booking"
    }

    # Lookup column: Room (links to the Rooms list)
    Add-PnPField -List $meetingsListName -DisplayName "Room" -InternalName "Room" -Type Lookup -AddToDefaultView
    $roomsId = (Get-PnPList -Identity $roomsListName).Id
    Set-PnPField -List $meetingsListName -Identity "Room" -Values @{
        LookupList  = $roomsId.ToString()
        LookupField = "Title"
    }

    Write-Host "  'Meetings' list created successfully." -ForegroundColor Green
}

Write-Host "`nDone! Both lists are ready." -ForegroundColor Cyan
