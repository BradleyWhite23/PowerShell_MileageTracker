# Load the required .NET assembly for Windows Forms
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
# Import the ImportExcel module for Excel export functionality [This is not working]
Import-Module ImportExcel


# ID logic for Unqiue Identifier 
function UnqiueID {
    param(
        [string]$Prefix = "ID"
    )
    $time   = Get-Date -Format "yyyyMMdd-HHmmss"
    $rand   = Get-Random -Minimum 100 -Maximum 999
    return "$Prefix-$time-$rand"
}

# Create the main form
$form = New-Object System.Windows.Forms.Form
$form.Text = "MilageTracker App"
$form.Size = New-Object System.Drawing.Size(460,200)
$form.StartPosition = "CenterScreen"

# Label for Instructions
$label = New-Object System.Windows.Forms.Label
$label.Text = "Select a location to log your visit:"
$label.Location = New-Object System.Drawing.Point(100,20)
$label.Size = New-Object System.Drawing.Size(300,20)
$label.Font = New-Object System.Drawing.Font("Arial",10,[System.Drawing.FontStyle]::Bold)
$form.Controls.Add($label)

# Button layout for Script set locations 
$button1 = New-Object System.Windows.Forms.Button
$button1.Text = "Waverley"
$button1.Location = New-Object System.Drawing.Point(20,60)
$form.Controls.Add($button1)
$button1.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
    $id = UnqiueID -Prefix "Waverley"

$row = [pscustomobject]@{
    ID       = $id
    Name     = "Waverley"
    Postcode = "DN12 4AB"
    Address  = "12 High Street, Denaby"
    Location = "Waverley"
    Date     = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    Notes    = "Routine Visit"
}

if (-not (Test-Path $csvPath)) {
    $row | Export-Csv $csvPath -NoTypeInformation
}
else {
    $row | Export-Csv $csvPath -NoTypeInformation -Append
}
    [System.Windows.Forms.MessageBox]::Show("Waverley location data added to data.csv")
})

$button2 = New-Object System.Windows.Forms.Button
$button2.Text = "Castle"
$button2.Location = New-Object System.Drawing.Point(100,60)
$form.Controls.Add($button2)
$button2.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
    $id = UnqiueID -Prefix "Castle"

$row = [pscustomobject]@{
    ID       = $id
    Name     = "Castle"
    Postcode = "DN12 4AB"
    Address  = "12 High Street, Denaby"
    Location = "Denaby"
    Date     = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    Notes    = "Routine Visit"
}

if (-not (Test-Path $csvPath)) {
    $row | Export-Csv $csvPath -NoTypeInformation
}
else {
    $row | Export-Csv $csvPath -NoTypeInformation -Append
}
    [System.Windows.Forms.MessageBox]::Show("Castle location data added to data.csv")
})

$button3 = New-Object System.Windows.Forms.Button
$button3.Text = "Edenthorpe"
$button3.Location = New-Object System.Drawing.Point(180,60)
$form.Controls.Add($button3)
$button3.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
    $id = UnqiueID -Prefix "Edenthorpe"

$row = [pscustomobject]@{
    ID       = $id
    Name     = "Edenthorpe"
    Postcode = "DN12 4AB"
    Address  = "12 High Street, Denaby"
    Location = "Edenthorpe"
    Date     = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    Notes    = "Test"
}

if (-not (Test-Path $csvPath)) {
    $row | Export-Csv $csvPath -NoTypeInformation
}
else {
    $row | Export-Csv $csvPath -NoTypeInformation -Append
}
    [System.Windows.Forms.MessageBox]::Show("Edenthorpe location data added to data.csv")
})

$button4 = New-Object System.Windows.Forms.Button
$button4.Text = "Denaby"
$button4.Location = New-Object System.Drawing.Point(260,60)
$form.Controls.Add($button4)
$button4.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
    $id = UnqiueID -Prefix "Denaby"

$row = [pscustomobject]@{
    ID       = $id
    Name     = "Denaby"
    Postcode = "DN12 4AB"
    Address  = "12 High Street, Denaby"
    Location = "Denaby"
    Date     = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    Notes    = "Test"
}

if (-not (Test-Path $csvPath)) {
    $row | Export-Csv $csvPath -NoTypeInformation
}
else {
    $row | Export-Csv $csvPath -NoTypeInformation -Append
}
    [System.Windows.Forms.MessageBox]::Show("Denaby location data added to data.csv")
})

$button4 = New-Object System.Windows.Forms.Button
$button4.Text = "Central "
$button4.Location = New-Object System.Drawing.Point(340,60)
$form.Controls.Add($button4)
$button4.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
    $id = UnqiueID -Prefix "Central"

$row = [pscustomobject]@{
    ID       = $id
    Name     = "Central"
    Postcode = "DN12 4AB"
    Address  = "12 High Street, Denaby"
    Location = "Central"
    Date     = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    Notes    = "Test"
}

if (-not (Test-Path $csvPath)) {
    $row | Export-Csv $csvPath -NoTypeInformation
}
else {
    $row | Export-Csv $csvPath -NoTypeInformation -Append
}
    [System.Windows.Forms.MessageBox]::Show("Central location data added to data.csv")
})

# Export-CSV Button [ Requires ImportExcel Module ] -- NOT WORKING ??
$button8 = New-Object System.Windows.Forms.Button
$button8.Text = "Export CSV - Excel"
$button8.Location = New-Object System.Drawing.Point(20,120)
$form.Controls.Add($button8)
$button8.Add_Click({
    $csvPath = "D:\Work Scripts\MilagePS\Data.csv"
    $excelPath = "C:\Users\white\Downloads\ExportedData.xlsx"

    if (Test-Path $csvPath) {
        $data = Import-Csv $csvPath
        $data | Export-Excel -Path $excelPath -AutoSize
        [System.Windows.Forms.MessageBox]::Show("Data exported to Downloads/ExportedData.xlsx")
    }
    else {
        [System.Windows.Forms.MessageBox]::Show("ERROR: No data to export.")
    }
})

# Button for User input set location
$button9 = New-Object System.Windows.Forms.Button
$button9.Text = "Custom"
$button9.Location = New-Object System.Drawing.Point(180,120)
$form.Controls.Add($button9)
$button9.Add_Click({
    $inputForm = New-Object System.Windows.Forms.Form
    $inputForm.Text = "Enter Custom Location"
    $inputForm.Size = New-Object System.Drawing.Size(400,400)
    $inputForm.StartPosition = "CenterScreen"

    # User Inputs fields for Custom Location
    $label_site = New-Object System.Windows.Forms.Label
    $label_site.Text = "ID Name:"
    $label_site.Location = New-Object System.Drawing.Point(10,20)
    $inputForm.Controls.Add($label_site)

    $textBox_site = New-Object System.Windows.Forms.TextBox
    $textBox_site.Location = New-Object System.Drawing.Point(110,20)
    $textBox_site.Size = New-Object System.Drawing.Size(250,20)
    $textBox_site.Text = "Example: Client Site" 
    $inputForm.Controls.Add($textBox_site)

    $label_postcode = New-Object System.Windows.Forms.Label
    $label_postcode.Text = "Postcode:"
    $label_postcode.Location = New-Object System.Drawing.Point(10,50)
    $inputForm.Controls.Add($label_postcode)

    $textBox_postcode = New-Object System.Windows.Forms.TextBox
    $textBox_postcode.Location = New-Object System.Drawing.Point(110,50)
    $textBox_postcode.Size = New-Object System.Drawing.Size(250,20)
    $textBox_postcode.Text = "Example: DN12 4AB"
    $inputForm.Controls.Add($textBox_postcode)

    $label_address = New-Object System.Windows.Forms.Label
    $label_address.Text = "Address:"
    $label_address.Location = New-Object System.Drawing.Point(10,80)
    $inputForm.Controls.Add($label_address)

    $textBox_address = New-Object System.Windows.Forms.TextBox
    $textBox_address.Location = New-Object System.Drawing.Point(110,80)
    $textBox_address.Size = New-Object System.Drawing.Size(250,20)
    $textBox_address.Text = "Example: 12 High Street, Denaby"
    $inputForm.Controls.Add($textBox_address)

    $label_location = New-Object System.Windows.Forms.Label
    $label_location.Location = New-Object System.Drawing.Point(10,110)
    $label_location.Text = "Site Name:"
    $inputForm.Controls.Add($label_location)

    $textBox_location = New-Object System.Windows.Forms.TextBox
    $textBox_location.Location = New-Object System.Drawing.Point(110,110)
    $textBox_location.Size = New-Object System.Drawing.Size(250,20)
    $textBox_location.Text = "Example: Denaby Main"
    $inputForm.Controls.Add($textBox_location)

    $label_date = New-Object System.Windows.Forms.Label
    $label_date.Location = New-Object System.Drawing.Point(10,140)
    $label_date.Text = "Date:"
    $inputForm.Controls.Add($label_date)

    $textBox_date = New-Object System.Windows.Forms.TextBox
    $textBox_date.Location = New-Object System.Drawing.Point(110,140)
    $textBox_date.Size = New-Object System.Drawing.Size(250,20)
    $textBox_date.Text = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    $inputForm.Controls.Add($textBox_date)

    $label_discloser = New-Object System.Windows.Forms.Label
    $label_discloser.Location = New-Object System.Drawing.Point(10,170)
    $label_discloser.Size = New-Object System.Drawing.Size(350,20)
    $label_discloser.Text = "Note: Please fill in all fields."
    $label_discloser.ForeColor = [System.Drawing.Color]::Red
    $inputForm.Controls.Add($label_discloser)

    $submitButton = New-Object System.Windows.Forms.Button
    $submitButton.Text = "Submit"
    $submitButton.Location = New-Object System.Drawing.Point(100,210)
    $inputForm.Controls.Add($submitButton)
    $submitButton.Add_Click({
        $csvPath = "D:\Work Scripts\MilagePS\Data.csv" # Path to your CSV file
        $id = UnqiueID -Prefix $textBox_site.Text

        $row = [pscustomobject]@{
            ID       = $id
            Name     = $textBox_site.Text
            Postcode = $textBox_postcode.Text
            Address  = $textBox_address.Text
            Location = $textBox_location.Text
            Date     = $textBox_date.Text
            Notes    = "Custom Entry"
        }
        
            if (-not (Test-Path $csvPath)) {
                $row | Export-Csv $csvPath -NoTypeInformation
            }
            else {
                $row | Export-Csv $csvPath -NoTypeInformation -Append
            }
            [System.Windows.Forms.MessageBox]::Show("Custom location data added to data.csv")
        $inputForm.Close()
    })
    [void]$inputForm.ShowDialog()
})

# Calculate button
$button10 = New-Object System.Windows.Forms.Button
$button10.Text = "Calculate"
$button10.Location = New-Object System.Drawing.Point(340,120)
$form.Controls.Add($button10)
    # Add API call here in future
    
$button10.Add_Click({
    # Placeholder for calculation logic
    [System.Windows.Forms.MessageBox]::Show("Calculate functionality is not yet implemented.")
})

[void]$form.ShowDialog()
