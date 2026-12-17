# Original Smile UI Automation bridge. No coordinates, credentials or direct SQL writes.
param([int]$NativePid,[int]$PO,[string]$Hotel,[string]$Vendor,[string]$VendorHex,[string]$VDate,[string]$IDate,[string]$DescHex,[string]$SeriHex,[string]$InvoiceHex)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes,System.Windows.Forms
$AE=[System.Windows.Automation.AutomationElement]
$TS=[System.Windows.Automation.TreeScope]
$CT=[System.Windows.Automation.ControlType]
$VP=[System.Windows.Automation.ValuePattern]::Pattern
$IP=[System.Windows.Automation.InvokePattern]::Pattern
$SP=[System.Windows.Automation.SelectionItemPattern]::Pattern
$headerSaved=$false
$stage=10
function Decode([string]$s){
    if($s -notmatch '^x(?:[0-9a-fA-F]{4})*$'){throw 'Invalid input.'}
    $out=New-Object Text.StringBuilder
    for($i=1;$i -lt $s.Length;$i+=4){[void]$out.Append([char][Convert]::ToInt32($s.Substring($i,4),16))}
    $out.ToString()
}
function Norm([string]$s){([string]$s -replace '&','').Trim().ToLowerInvariant()}
function Desc($el){
    @($el.FindAll($TS::Descendants,[System.Windows.Automation.Condition]::TrueCondition)|Where-Object{$_.Current.ProcessId -eq $NativePid -and -not $_.Current.IsOffscreen})
}
function FindWindow([string]$name){
    $cond=[System.Windows.Automation.PropertyCondition]::new($AE::ProcessIdProperty,$NativePid)
    $end=[DateTime]::UtcNow.AddSeconds(10)
    do{
        $hits=@()
        foreach($root in @($AE::RootElement.FindAll($TS::Children,$cond))){
            if((Norm $root.Current.Name) -eq (Norm $name)){$hits+=,$root}
            $hits+=@(Desc $root|Where-Object{(Norm $_.Current.Name) -eq (Norm $name) -and $_.Current.ControlType -in @($CT::Pane,$CT::Window)})
        }
        if($hits.Count -eq 1){return $hits[0]}
        if($hits.Count -gt 1){throw "Ambiguous window: $name"}
        Start-Sleep -Milliseconds 250
    }while([DateTime]::UtcNow -lt $end)
    throw "Native window not found: $name"
}
function Exact($root,[string[]]$names,$type){
    $n=@($names|ForEach-Object{Norm $_})
    $hits=@(Desc $root|Where-Object{$_.Current.ControlType -eq $type -and $_.Current.IsEnabled -and $n -contains (Norm $_.Current.Name)})
    if($hits.Count -ne 1){throw "Expected unique native control: $($names -join '/')"}
    $hits[0]
}
function GetPattern($el,$pattern){
    $p=$null
    if(-not $el.TryGetCurrentPattern($pattern,[ref]$p)){throw "Unsupported native control: $($el.Current.Name)"}
    $p
}
function InvokeControl($el){(GetPattern $el $IP).Invoke()}
function Field($root,[string]$id,[string[]]$names,[switch]$Left){
    $all=@(Desc $root)
    $n=@($names|ForEach-Object{Norm $_})
    $edits=@($all|Where-Object{$_.Current.IsEnabled -and $_.Current.ControlType -in @($CT::Edit,$CT::ComboBox)})
    $hits=@($edits|Where-Object{$_.Current.AutomationId -eq $id})
    if($hits.Count -eq 1){return $hits[0]}
    $hits=@($edits|Where-Object{
        $label=$_.Current.LabeledBy
        ($n -contains (Norm $_.Current.Name)) -or ($null -ne $label -and $n -contains (Norm $label.Current.Name))
    })
    if($hits.Count -eq 1 -and -not $Left){return $hits[0]}
    $labels=@($all|Where-Object{$_.Current.ControlType -eq $CT::Text -and $n -contains (Norm $_.Current.Name)})
    if($Left -and $labels.Count -eq 2){$labels=@($labels|Sort-Object {$_.Current.BoundingRectangle.Left}|Select-Object -First 1)}
    if($labels.Count -ne 1){throw "Cannot identify field: $id"}
    $r=$labels[0].Current.BoundingRectangle
    $hits=@($edits|Where-Object{
        $b=$_.Current.BoundingRectangle
        $b.Left -ge ($r.Right-3) -and ($b.Left-$r.Right) -lt 180 -and [Math]::Abs(($b.Top+$b.Bottom-$r.Top-$r.Bottom)/2) -lt 12
    }|Sort-Object {$_.Current.BoundingRectangle.Left})
    if($hits.Count -ne 1){throw "Ambiguous field: $id"}
    $hits[0]
}
function Put($el,[string]$v){
    $p=GetPattern $el $VP
    if($p.Current.IsReadOnly){throw 'Native field read only.'}
    $p.SetValue($v)
    if($p.Current.Value.Trim() -ne $v.Trim()){throw 'Native field readback mismatch.'}
}
function Row($root,[string]$code){
    $hits=@()
    foreach($el in @(Desc $root|Where-Object{$_.Current.ControlType -in @($CT::DataItem,$CT::ListItem)})){
        $texts=@($el.Current.Name)+@(Desc $el|ForEach-Object{$_.Current.Name})
        if(@($texts|Where-Object{$_ -match ('(^|[^0-9])'+[regex]::Escape($code)+'([^0-9]|$)')}).Count -gt 0){$hits+=,$el}
    }
    if($hits.Count -ne 1){throw "Native grid row $code is not uniquely accessible."}
    $hits[0]
}
function Confirm([string]$msg){
    [System.Windows.Forms.MessageBox]::Show($msg,'Smile Auto','YesNo','Question','Button2') -eq [System.Windows.Forms.DialogResult]::Yes
}
try{
    if($PO -le 0 -or $Vendor -notmatch '^[0-9]{1,9}$' -or $Hotel -notmatch '^[A-Za-z0-9_-]{1,20}$'){throw 'Invalid PO context.'}
    if((Get-Process -Id $NativePid).ProcessName -ne 'SMILEACC'){throw 'Wrong process.'}
    $stage=11
    $list=FindWindow 'List Of Receiving'
    $stage=12
    InvokeControl (Exact $list @('Add','Them',('Th'+[char]0xEA+'m'),('Th'+[char]0xAA+'m')) $CT::Button)
    $stage=13
    $header=FindWindow 'Receiving Header'
    $stage=14
    (GetPattern (Exact $header @('PO','Co PO',('C'+[char]0xF3+' PO'),('C'+[char]0xE3+' PO')) $CT::RadioButton) $SP).Select()
    $stage=15
    Put (Field $header 'tbVendorName' @('Vendor Name')) (Decode $VendorHex)
    InvokeControl (Exact $header @('Search...','Search') $CT::Button)
    Start-Sleep -Milliseconds 600
    $stage=16
    $row=Row $header $Vendor
    $selection=$null
    if($row.TryGetCurrentPattern($SP,[ref]$selection)){$selection.Select()}else{InvokeControl $row}
    $code=Field $header 'txtVendorCode' @('Vendor','VendorCode',('Nh'+[char]0xE0+' cung c'+[char]0x1EA5+'p'),('Nh'+[char]0xB5+' cung c'+[char]0xCA+'p'))
    if((GetPattern $code $VP).Current.Value.Trim() -ne $Vendor){throw 'Native vendor not verified.'}
    $stage=17
    $v=Field $header 'dtpVDate' @('V. Date','VDate',('Ng'+[char]0xE0+'y'),('Ng'+[char]0xB5+'y'))
    $iv=Field $header 'dtIDate' @('Invoice Date',('Ng'+[char]0xE0+'y h'+[char]0xF3+'a '+[char]0x111+[char]0x1A1+'n'),('Ng'+[char]0xB5+'y ho'+[char]0xB8+' '+[char]0xAE+[char]0xAC+'n'))
    if($AE::Compare($v,$iv)){throw 'Date controls not distinct.'}
    $desc=Field $header 'txtVDescription' @('Description',('Di'+[char]0x1EC5+'n gi'+[char]0x1EA3+'i'),('Di'+[char]0xD4+'n gi'+[char]0xB6+'i')) -Left
    Put $v $VDate; Put $iv $IDate; Put $desc (Decode $DescHex)
    if((Decode $SeriHex) -ne ''){Put (Field $header 'txtInvoiceSeri' @('Invoice Seri','Serie')) (Decode $SeriHex)}
    if((Decode $InvoiceHex) -ne ''){Put (Field $header 'txtInvoiceNumber' @('Number','Invoice Number')) (Decode $InvoiceHex)}
    $stage=18
    $save=Exact $header @('Save','Luu',('L'+[char]0x1B0+'u'),('L'+[char]0xAD+'u')) $CT::Button
    if(-not(Confirm "Review the native header. Hotel $Hotel, vendor $Vendor, PO $PO. Save real unposted voucher?")){exit 2}
    $stage=20
    $headerSaved=$true
    InvokeControl $save
    $stage=21
    $items=FindWindow 'Receiving Items'
    $stage=22
    Put (Field $items 'tbPOID' @('POID','PO ID','Chon',('Ch'+[char]0x1ECD+'n'),('Ch'+[char]0xE4+'n'))) ([string]$PO)
    InvokeControl (Exact $items @('PO...','PO') $CT::Button)
    Start-Sleep -Milliseconds 700
    $stage=23
    InvokeControl (Row $items ([string]$PO))
    $stage=24
    [void][System.Windows.Forms.MessageBox]::Show('Check the native item grid, invoice, warehouse, unit and totals. If necessary, double-click the exact PO. Close Receiving Items normally without posting. Then click OK here to verify SQL.','Smile Auto')
    exit 0
}catch{
    $note=if($headerSaved){'A header may already exist. Complete or remove it in original Smile before retrying.'}else{'No Save was invoked. Close the unsaved form or complete manually.'}
    [void][System.Windows.Forms.MessageBox]::Show(('Stage '+$stage+': '+$_.Exception.Message)+[Environment]::NewLine+$note,'Smile Auto - native bridge stopped')
    exit $stage
}
