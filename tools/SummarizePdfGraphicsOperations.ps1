# Summarizes PDF graphics-operation rollups across runs.

param(
    [Parameter(Mandatory = $true)]
    [string] $InputJson,

    [string[]] $Kinds = @("Stroke", "Fill", "FillStroke", "Clip"),

    [string[]] $Operators = @(),

    [int] $PageNumber = 0,

    [double] $BoundsPrecision = 0.001,

    [int] $Top = 0
)

$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "JsonArray.ps1")
. (Join-Path $PSScriptRoot "PdfGraphicsOperationSelection.ps1")
. (Join-Path $PSScriptRoot "PathHelpers.ps1")

function Round-Bounds([double] $Value) {
    if ($BoundsPrecision -le 0d) {
        return $Value
    }

    $rounded = [Math]::Round([Math]::Round($Value / $BoundsPrecision) * $BoundsPrecision, 6)
    if ([Math]::Abs($rounded) -lt ($BoundsPrecision / 2d)) {
        return 0d
    }

    return $rounded
}

$allOperations = Read-JsonArray $InputJson
$operations = Select-PdfGraphicsOperations $allOperations $Kinds $Operators

if ($PageNumber -gt 0) {
    $operations = @($operations | Where-Object { [int]$_.PageNumber -eq $PageNumber })
}

$buckets = @{}
foreach ($operation in $operations) {
    $operator = OperationSourceOperator $operation
    $minX = Round-Bounds ([double]$operation.MinX)
    $minY = Round-Bounds ([double]$operation.MinY)
    $maxX = Round-Bounds ([double]$operation.MaxX)
    $maxY = Round-Bounds ([double]$operation.MaxY)
    $key = @(
        [int]$operation.PageNumber,
        [string]$operation.Kind,
        $operator,
        (IntValue $operation.SegmentCount),
        (IntValue $operation.MoveCount),
        (IntValue $operation.LineCount),
        (IntValue $operation.CurveCount),
        (IntValue $operation.CloseCount),
        $minX,
        $minY,
        $maxX,
        $maxY
    ) -join "|"

    if (-not $buckets.ContainsKey($key)) {
        $buckets[$key] = [pscustomobject]@{
            PageNumber = [int]$operation.PageNumber
            Kind = [string]$operation.Kind
            Operator = $operator
            SegmentCount = IntValue $operation.SegmentCount
            MoveCount = IntValue $operation.MoveCount
            LineCount = IntValue $operation.LineCount
            CurveCount = IntValue $operation.CurveCount
            CloseCount = IntValue $operation.CloseCount
            MinX = $minX
            MinY = $minY
            MaxX = $maxX
            MaxY = $maxY
            Count = 0
        }
    }

    $buckets[$key].Count++
}

$rows = @($buckets.Values | Sort-Object PageNumber, Kind, Operator, MinY, MinX, MaxY, MaxX, SegmentCount, CloseCount)
if ($Top -gt 0) {
    $rows = @($rows | Sort-Object Count -Descending | Select-Object -First $Top)
}

[pscustomobject]@{
    InputJson = (Resolve-Path -LiteralPath $InputJson).Path
    PageNumber = $PageNumber
    OperationCount = $operations.Count
    BucketCount = $rows.Count
    Buckets = $rows
} | ConvertTo-Json -Depth 5
