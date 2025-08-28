Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

try {
    # Function to clean filenames
    function Clean-FileName {
        param([string]$name)
        $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
        $cleanName = $name.Trim()
        foreach ($char in $invalidChars) {
            $cleanName = $cleanName -replace [regex]::Escape($char), '_'
        }
        return $cleanName
    }

    # Function to compress files
    function Compress-Files {
        param([string[]]$files, [string]$outputPath)
        $sevenZipPath = "C:\Program Files\7-Zip\7z.exe"
        if (Test-Path $sevenZipPath) {
            & $sevenZipPath a $outputPath $files | Out-Null
            return "7z"
        } else {
            $zipPath = $outputPath -replace '\.7z$', '.zip'
            Compress-Archive -Path $files -DestinationPath $zipPath -Force
            return "zip"
        }
    }

    # Create main form
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Batch File Processor Tool"
    $form.Size = New-Object System.Drawing.Size(520, 650)
    $form.StartPosition = "CenterScreen"
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedSingle
    $form.MaximizeBox = $false

    # Title label
    $labelTitle = New-Object System.Windows.Forms.Label
    $labelTitle.Location = New-Object System.Drawing.Point(20, 20)
    $labelTitle.Size = New-Object System.Drawing.Size(480, 60)
    $labelTitle.Text = "Batch File Processor Tool`nDrag and drop files or click Browse. This tool copies files, renames based on list, and compresses to 7z."
    $labelTitle.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Regular)
    $form.Controls.Add($labelTitle)

    # Source file section
    $labelSource = New-Object System.Windows.Forms.Label
    $labelSource.Location = New-Object System.Drawing.Point(20, 90)
    $labelSource.Size = New-Object System.Drawing.Size(100, 25)
    $labelSource.Text = "Source File:"
    $labelSource.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($labelSource)

    $textBoxSource = New-Object System.Windows.Forms.TextBox
    $textBoxSource.Location = New-Object System.Drawing.Point(130, 90)
    $textBoxSource.Size = New-Object System.Drawing.Size(280, 25)
    $textBoxSource.AllowDrop = $true
    $textBoxSource.Add_DragEnter({
        if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) {
            $_.Effect = [Windows.Forms.DragDropEffects]::Copy
        }
    })
    $textBoxSource.Add_DragDrop({
        $files = $_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)
        $textBoxSource.Text = $files[0]
    })
    $form.Controls.Add($textBoxSource)

    $buttonBrowseSource = New-Object System.Windows.Forms.Button
    $buttonBrowseSource.Location = New-Object System.Drawing.Point(420, 90)
    $buttonBrowseSource.Size = New-Object System.Drawing.Size(70, 25)
    $buttonBrowseSource.Text = "Browse"
    $buttonBrowseSource.Add_Click({
        $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
        $openFileDialog.Filter = "All files (*.*)|*.*"
        if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $textBoxSource.Text = $openFileDialog.FileName
        }
    })
    $form.Controls.Add($buttonBrowseSource)

    # Parts list file section
    $labelTxt = New-Object System.Windows.Forms.Label
    $labelTxt.Location = New-Object System.Drawing.Point(20, 130)
    $labelTxt.Size = New-Object System.Drawing.Size(100, 25)
    $labelTxt.Text = "Parts List:"
    $labelTxt.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($labelTxt)

    $textBoxTxt = New-Object System.Windows.Forms.TextBox
    $textBoxTxt.Location = New-Object System.Drawing.Point(130, 130)
    $textBoxTxt.Size = New-Object System.Drawing.Size(280, 25)
    $textBoxTxt.AllowDrop = $true
    $textBoxTxt.Add_DragEnter({
        if ($_.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) {
            $_.Effect = [Windows.Forms.DragDropEffects]::Copy
        }
    })
    $textBoxTxt.Add_DragDrop({
        $files = $_.Data.GetData([Windows.Forms.DataFormats]::FileDrop)
        $textBoxTxt.Text = $files[0]
    })
    $form.Controls.Add($textBoxTxt)

    $buttonBrowseTxt = New-Object System.Windows.Forms.Button
    $buttonBrowseTxt.Location = New-Object System.Drawing.Point(420, 130)
    $buttonBrowseTxt.Size = New-Object System.Drawing.Size(70, 25)
    $buttonBrowseTxt.Text = "Browse"
    $buttonBrowseTxt.Add_Click({
        $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
        $openFileDialog.Filter = "Text files (*.txt)|*.txt|All files (*.*)|*.*"
        if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $textBoxTxt.Text = $openFileDialog.FileName
        }
    })
    $form.Controls.Add($buttonBrowseTxt)

    # Manual input section
    $radioManual = New-Object System.Windows.Forms.RadioButton
    $radioManual.Location = New-Object System.Drawing.Point(20, 170)
    $radioManual.Size = New-Object System.Drawing.Size(200, 25)
    $radioManual.Text = "Or enter parts list manually:"
    $radioManual.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Regular)
    $form.Controls.Add($radioManual)

    $textBoxManual = New-Object System.Windows.Forms.TextBox
    $textBoxManual.Location = New-Object System.Drawing.Point(20, 200)
    $textBoxManual.Size = New-Object System.Drawing.Size(470, 80)
    $textBoxManual.Multiline = $true
    $textBoxManual.ScrollBars = "Vertical"
    $textBoxManual.Text = "(Enter one part number per line. This will be used to rename copies of the source file.)"
    $textBoxManual.Font = New-Object System.Drawing.Font("Arial", 9, [System.Drawing.FontStyle]::Regular)
    $form.Controls.Add($textBoxManual)

    # Output settings
    $labelOutput = New-Object System.Windows.Forms.Label
    $labelOutput.Location = New-Object System.Drawing.Point(20, 290)
    $labelOutput.Size = New-Object System.Drawing.Size(100, 25)
    $labelOutput.Text = "Output Name:"
    $labelOutput.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($labelOutput)

    $textBoxOutput = New-Object System.Windows.Forms.TextBox
    $textBoxOutput.Location = New-Object System.Drawing.Point(130, 290)
    $textBoxOutput.Size = New-Object System.Drawing.Size(280, 25)
    $textBoxOutput.Text = "archive.7z"
    $form.Controls.Add($textBoxOutput)

    $labelFinal = New-Object System.Windows.Forms.Label
    $labelFinal.Location = New-Object System.Drawing.Point(20, 330)
    $labelFinal.Size = New-Object System.Drawing.Size(100, 30)
    $labelFinal.Text = "Final Name`n(Optional):"
    $labelFinal.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($labelFinal)

    $textBoxFinal = New-Object System.Windows.Forms.TextBox
    $textBoxFinal.Location = New-Object System.Drawing.Point(130, 330)
    $textBoxFinal.Size = New-Object System.Drawing.Size(280, 25)
    $form.Controls.Add($textBoxFinal)

    # Options
    $checkBoxKeep = New-Object System.Windows.Forms.CheckBox
    $checkBoxKeep.Location = New-Object System.Drawing.Point(20, 370)
    $checkBoxKeep.Size = New-Object System.Drawing.Size(350, 25)
    $checkBoxKeep.Text = "Keep copied files (default: delete temp files)"
    $checkBoxKeep.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Regular)
    $form.Controls.Add($checkBoxKeep)

    # Progress bar
    $progressBar = New-Object System.Windows.Forms.ProgressBar
    $progressBar.Location = New-Object System.Drawing.Point(20, 410)
    $progressBar.Size = New-Object System.Drawing.Size(470, 25)
    $progressBar.Minimum = 0
    $progressBar.Maximum = 100
    $progressBar.Value = 0
    $form.Controls.Add($progressBar)

    # Status label
    $labelStatus = New-Object System.Windows.Forms.Label
    $labelStatus.Location = New-Object System.Drawing.Point(20, 440)
    $labelStatus.Size = New-Object System.Drawing.Size(470, 25)
    $labelStatus.Text = "Ready"
    $labelStatus.Font = New-Object System.Drawing.Font("Arial", 9, [System.Drawing.FontStyle]::Italic)
    $form.Controls.Add($labelStatus)

    # Description
    $labelDesc = New-Object System.Windows.Forms.Label
    $labelDesc.Location = New-Object System.Drawing.Point(20, 470)
    $labelDesc.Size = New-Object System.Drawing.Size(470, 60)
    $labelDesc.Text = "This tool copies the source file and renames based on the parts list, then compresses to 7z format.`nRecommend installing 7-Zip for best compression, otherwise will use ZIP format."
    $labelDesc.Font = New-Object System.Drawing.Font("Arial", 9, [System.Drawing.FontStyle]::Regular)
    $form.Controls.Add($labelDesc)

    # Process button
    $buttonRun = New-Object System.Windows.Forms.Button
    $buttonRun.Location = New-Object System.Drawing.Point(200, 540)
    $buttonRun.Size = New-Object System.Drawing.Size(120, 50)
    $buttonRun.Text = "Start Processing"
    $buttonRun.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
    $buttonRun.BackColor = [System.Drawing.Color]::LightBlue
    $buttonRun.Add_Click({
        try {
            $sourceFile = $textBoxSource.Text
            $output7z = $textBoxOutput.Text
            $rename7z = $textBoxFinal.Text
            $keepCopies = $checkBoxKeep.Checked

            if (-not $sourceFile -or -not (Test-Path $sourceFile)) {
                [System.Windows.Forms.MessageBox]::Show("Please select a valid source file.", "Error")
                return
            }

            # Get names from TXT or manual input
            if ($radioManual.Checked) {
                $names = $textBoxManual.Text -split "`n" | Where-Object { $_ -ne "" -and $_ -notlike "(*" }
            } else {
                $txtFile = $textBoxTxt.Text
                if (-not $txtFile -or -not (Test-Path $txtFile)) {
                    [System.Windows.Forms.MessageBox]::Show("Please select a valid parts list file.", "Error")
                    return
                }
                $names = Get-Content -Encoding UTF8 $txtFile
            }

            if ($names.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("No parts list found.", "Error")
                return
            }

            $buttonRun.Enabled = $false
            $progressBar.Value = 0
            $labelStatus.Text = "Processing..."

            # Process files
            $ext = [System.IO.Path]::GetExtension($sourceFile)
            $copiedFiles = @()
            $total = $names.Count
            
            for ($i = 0; $i -lt $total; $i++) {
                $name = $names[$i]
                $cleanName = Clean-FileName -name $name
                $dest = "$cleanName$ext"
                Copy-Item $sourceFile $dest
                $copiedFiles += $dest
                $progressBar.Value = [math]::Round(($i + 1) / $total * 50)
                $labelStatus.Text = "Copied $($i + 1) / $total files..."
                [System.Windows.Forms.Application]::DoEvents()
            }

            $labelStatus.Text = "Compressing files..."
            $compressionType = Compress-Files -files $copiedFiles -outputPath $output7z

            if ($compressionType -eq "zip") {
                $output7z = $output7z -replace '\.7z$', '.zip'
                [System.Windows.Forms.MessageBox]::Show("7-Zip not found, used ZIP compression instead.", "Info")
            }

            $progressBar.Value = 75

            if ($rename7z) {
                $newName = $rename7z
                if ($compressionType -eq "zip" -and -not $newName.EndsWith('.zip')) {
                    $newName += '.zip'
                } elseif ($compressionType -eq "7z" -and -not $newName.EndsWith('.7z')) {
                    $newName += '.7z'
                }
                Rename-Item $output7z $newName
                $output7z = $newName
            }

            $progressBar.Value = 90

            if (-not $keepCopies) {
                Remove-Item $copiedFiles
                $labelStatus.Text = "Cleaning up temp files..."
            }

            $progressBar.Value = 100
            $labelStatus.Text = "Completed!"
            $buttonRun.Enabled = $true

            [System.Windows.Forms.MessageBox]::Show("Task completed! Compressed to $compressionType format: $output7z", "Success")
        } catch {
            $buttonRun.Enabled = $true
            $labelStatus.Text = "Error occurred!"
            $progressBar.Value = 0
            [System.Windows.Forms.MessageBox]::Show("An error occurred during processing: $($_.Exception.Message)", "Processing Error")
        }
    })
    $form.Controls.Add($buttonRun)

    # Show the form
    $form.ShowDialog()

} catch {
    Write-Host "GUI application error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Stack trace: $($_.Exception.StackTrace)" -ForegroundColor Yellow
    [System.Windows.Forms.MessageBox]::Show("An error occurred: $($_.Exception.Message)", "Error")
}
