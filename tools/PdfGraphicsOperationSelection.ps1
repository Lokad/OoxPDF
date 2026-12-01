function OperationSourceOperator($Operation) {
    if ($null -eq $Operation) {
        return ""
    }

    if ([string]$Operation.SourceOperator -ne "") {
        return [string]$Operation.SourceOperator
    }

    return [string]$Operation.Operator
}

function Select-PdfGraphicsOperations($Operations, [string[]] $Kinds, [string[]] $Operators) {
    $selectedKinds = @($Kinds | ForEach-Object { [string]$_ -split "," } | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" })
    $selectedOperators = @($Operators | ForEach-Object { [string]$_ -split "," } | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" })
    return ,@($Operations | Where-Object {
        $selectedKinds -contains $_.Kind -and
        ($selectedOperators.Count -eq 0 -or $selectedOperators -contains (OperationSourceOperator $_))
    })
}
