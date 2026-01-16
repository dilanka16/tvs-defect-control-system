<?php
// --- SQL SERVER CONNECTION ---
$serverName = "192.168.5.253";
$connectionOptions = [
    "Database" => "GTDBSLTL",
    "Uid" => "sa",
    "PWD" => "abcd@abcd",
    "TrustServerCertificate" => true,
    "CharacterSet" => "UTF-8"
];

$conn = sqlsrv_connect($serverName, $connectionOptions);
if ($conn === false) {
    die("Database connection failed: " . print_r(sqlsrv_errors(), true));
}

// --- Check if date parameter is provided ---
date_default_timezone_set('Asia/Colombo');
$selectedDate = isset($_GET['date']) ? $_GET['date'] : null;

if ($selectedDate) {
    // Use selected date
    $selectedDateTime = new DateTime($selectedDate);
    $startDate = $selectedDateTime->format('Y-m-d 07:00:00');
    $endDate = $selectedDateTime->modify('+1 day')->format('Y-m-d 06:59:59');
} else {
    // Define LIVE production day range (07:00 → next day 06:59)
    $now = new DateTime();
    $today7am = new DateTime('today 07:00:00');
    $tomorrow7am = new DateTime('tomorrow 07:00:00');

    if ($now < $today7am) {
        $startDate = (new DateTime('yesterday 07:00:00'))->format('Y-m-d H:i:s');
        $endDate   = $today7am->modify('-1 second')->format('Y-m-d H:i:s');
    } else {
        $startDate = $today7am->format('Y-m-d H:i:s');
        $endDate   = $tomorrow7am->modify('-1 second')->format('Y-m-d H:i:s');
    }
}

// --- Fetch production data ---
$sql = "
    SELECT 
        s1.Press,
        s.StencilNo,
        DATEPART(HOUR, s.CreatedDate) AS HourSlot,
        s.ActualGtWeight
    FROM ProductionSWspecDetails AS s
    JOIN ProductionDetails_Stage3 AS s1 ON s.StencilNo = s1.StencilNo
    WHERE s.CreatedDate >= ? AND s.CreatedDate <= ?
    AND s1.Press IN('CP 102', 'CP 103', 'CP 104', 'CP 105', 'CP 106', 'CP 107', 'CP 152', 'CP 151', 'CP 153', 'CP 154', 'CP 155', 'CP 156', 'CP 157', 'CP 158', 'CP 159')
";
$params = [$startDate, $endDate];
$stmt = sqlsrv_query($conn, $sql, $params);
if ($stmt === false) {
    die("SQL query failed: " . print_r(sqlsrv_errors(), true));
}

// --- Organize data ---
$pressData = [];
$pressTotals = [];
$allPresses = ['CP 102', 'CP 103', 'CP 104', 'CP 105', 'CP 106', 'CP 107', 'CP 152', 'CP 151', 'CP 153', 'CP 154', 'CP 155', 'CP 156', 'CP 157', 'CP 158', 'CP 159'];

// Initialize press totals
foreach ($allPresses as $press) {
    $pressTotals[$press] = [
        'actual' => 0,
        'stencils' => [],
        'stencilCount' => 0, // Total stencil count
        'defects' => 0,
        'rejects' => 0,
        'loss' => 0
    ];
}

$totalStencilCount = 0; // Global total stencil count

while ($row = sqlsrv_fetch_array($stmt, SQLSRV_FETCH_ASSOC)) {
    $press = $row['Press'] ?? 'Unknown';
    $hour = (int)$row['HourSlot'];
    $stencil = $row['StencilNo'];
    $weight = isset($row['ActualGtWeight']) ? round($row['ActualGtWeight'], 2) : 0;

    if (!isset($pressData[$press][$hour])) {
        $pressData[$press][$hour] = [
            'weight' => 0,
            'tyres' => 0,
            'stencils' => []
        ];
    }

    $pressData[$press][$hour]['weight'] += $weight;
    $pressData[$press][$hour]['tyres'] += 1;
    $pressData[$press][$hour]['stencils'][] = $stencil;
    
    // Update press totals
    if (isset($pressTotals[$press])) {
        $pressTotals[$press]['actual'] += $weight;
        $pressTotals[$press]['stencilCount']++; // Count each stencil
        if (!in_array($stencil, $pressTotals[$press]['stencils'])) {
            $pressTotals[$press]['stencils'][] = $stencil;
        }
    }
    
    $totalStencilCount++; // Global count
}

sqlsrv_free_stmt($stmt);
sqlsrv_close($conn);

// --- Calculate FTR (First Time Right) ---
$totalNonDefects = 0; // We'll need to track this from user input later
// For now, initialize it as 0 - it will be updated by JavaScript

// --- Ordered hours ---
$orderedHours = array_merge(range(7, 23), range(0, 6));
?>
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Press vs Hour Dashboard (Live)</title>

<!-- jsPDF + AutoTable -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.31/jspdf.plugin.autotable.min.js"></script>

<!-- SheetJS for Excel Export -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>

<style>
body { font-family: "Segoe UI", Arial, sans-serif; background: #f4f6f8; padding:20px; }
h2 { text-align:center; }
.date-picker { display: flex; justify-content: center; align-items: center; margin: 20px 0; gap: 10px; }
.date-picker label { font-weight: bold; }
.date-picker input { padding: 8px; border: 1px solid #ccc; border-radius: 4px; }
.date-picker button { background: #0078D7; color: #fff; border: none; padding: 8px 16px; cursor: pointer; border-radius: 4px; }
.btn-save { display:block; margin:10px auto; background:#0078D7; color:#fff; border:none; padding:10px 20px; cursor:pointer; border-radius:6px; }
table { border-collapse: collapse; margin:20px auto; background:white; }
th, td { border:1px solid #ccc; padding:6px; text-align:center; font-size:13px; }
.press-col { font-weight:bold; background:#e8f1ff; }
.slot-header { writing-mode:vertical-rl; transform:rotate(180deg); }
.loss { color:red; font-weight:bold; }
.nloss { color:green; font-weight:bold; }
.actual-positive { color:green; font-weight:bold; }
.actual-cell { background: orange; }
.live-indicator { 
    display: inline-block; 
    width: 10px; 
    height: 10px; 
    background-color: red; 
    border-radius: 50%; 
    margin-right: 5px;
    animation: blink 1s infinite;
}
@keyframes blink {
    0% { opacity: 1; }
    50% { opacity: 0.3; }
    100% { opacity: 1; }
}

/* Summary Section Styles */
.summary-section { margin: 20px auto; max-width: 1200px; }
.summary-title { text-align: center; font-size: 18px; font-weight: bold; margin-bottom: 10px; }
.summary-container { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 20px; }
.summary-card { flex: 1; min-width: 200px; background: white; border-radius: 8px; padding: 15px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
.summary-card h3 { margin-top: 0; color: #0078D7; border-bottom: 1px solid #eee; padding-bottom: 8px; }
.summary-value { font-size: 24px; font-weight: bold; text-align: center; margin: 10px 0; }
.summary-label { text-align: center; color: #666; font-size: 14px; }
.summary-total { background: #f0f8ff; border-left: 4px solid #0078D7; }

.press-summary-table { width: 100%; border-collapse: collapse; margin-top: 10px; }
.press-summary-table th, .press-summary-table td { padding: 8px; text-align: center; border: 1px solid #ddd; }
.press-summary-table th { background: #0078D7; color: white; }
.press-summary-table tr:nth-child(even) { background: #f9f9f9; }
.press-summary-table tr:hover { background: #f0f0f0; }

/* Press Summary Section */
.press-summary-section { 
    margin: 20px auto; 
    max-width: 1200px; 
    display: none; /* Hidden by default */
}
.press-summary-toggle {
    background: #28a745;
    color: white;
    border: none;
    padding: 10px 20px;
    cursor: pointer;
    border-radius: 6px;
    font-weight: bold;
    margin: 10px auto;
    display: block;
}
.press-summary-toggle:hover {
    background: #218838;
}

/* Button Container */
.button-container {
    display: flex;
    justify-content: center;
    gap: 10px;
    margin: 20px auto;
    flex-wrap: wrap;
    max-width: 1200px;
}

/* Stencil and Defect Styles */
.stencil-select-container, .defect-select-container, .reject-select-container {
    margin-top: 5px;
}
.stencil-select, .defect-select, .reject-select {
    width: 100%;
    padding: 3px;
    font-size: 11px;
    border: 1px solid #ccc;
    border-radius: 3px;
    background: white;
}
.stencil-select[multiple] {
    height: 60px !important;
    font-size: 10px !important;
}

/* Multiple select hint */
.multiple-select-hint {
    font-size: 9px;
    color: #666;
    margin-top: 2px;
    font-style: italic;
}

/* OK Button Styles */
.ok-button-container {
    display: none;
    margin-top: 5px;
}
.ok-button {
    background: #28a745;
    color: white;
    border: none;
    padding: 4px 8px;
    border-radius: 3px;
    cursor: pointer;
    font-size: 10px;
    width: 100%;
}
.ok-button:hover {
    background: #218838;
}

/* Loss Reason Styles */
.loss-reason-container {
    display: none;
    margin-top: 5px;
    padding: 5px;
    background: #fff0f0;
    border-radius: 4px;
    border: 1px solid #ffcccc;
}
.loss-reason-select {
    width: 100%;
    padding: 3px;
    font-size: 11px;
    border: 1px solid #ff9999;
    border-radius: 3px;
    background: white;
}

/* Loss Reasons Summary Styles */
.loss-reasons-summary {
    margin-top: 20px;
    padding: 15px;
    background: white;
    border-radius: 8px;
    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
}
.loss-reasons-summary h3 {
    margin-top: 0;
    color: #dc3545;
    border-bottom: 1px solid #eee;
    padding-bottom: 8px;
}
.loss-reason-item {
    margin: 5px 0;
    padding: 5px;
    background: #fff5f5;
    border-radius: 4px;
    border-left: 4px solid #dc3545;
}

/* Detailed Summary Styles */
.detailed-summary-section {
    margin: 20px auto;
    max-width: 1200px;
    display: none;
}
.detailed-summary-table {
    width: 100%;
    border-collapse: collapse;
    margin-top: 10px;
}
.detailed-summary-table th, .detailed-summary-table td {
    padding: 8px;
    text-align: center;
    border: 1px solid #ddd;
    font-size: 12px;
}
.detailed-summary-table th {
    background: #28a745;
    color: white;
}
.detailed-summary-table tr:nth-child(even) {
    background: #f9f9f9;
}

/* Auto-refresh notification */
.auto-refresh-notification {
    position: fixed;
    top: 10px;
    right: 10px;
    background: #ffc107;
    color: #856404;
    padding: 8px 12px;
    border-radius: 4px;
    font-size: 12px;
    font-weight: bold;
    z-index: 1000;
    box-shadow: 0 2px 4px rgba(0,0,0,0.2);
}

/* Tooltip Styles */
.tooltip {
    position: relative;
    display: inline-block;
    cursor: help;
}
.tooltip .tooltiptext {
    visibility: hidden;
    width: 200px;
    background-color: #555;
    color: #fff;
    text-align: center;
    border-radius: 6px;
    padding: 8px;
    position: absolute;
    z-index: 1;
    bottom: 125%;
    left: 50%;
    margin-left: -100px;
    opacity: 0;
    transition: opacity 0.3s;
    font-size: 12px;
    font-weight: normal;
}
.tooltip:hover .tooltiptext {
    visibility: visible;
    opacity: 1;
}

/* Plan Input Visibility Control */
.plan-input-container {
    margin-top: 5px;
}
.plan-input {
    width: 80px;
    padding: 2px;
    font-size: 11px;
    text-align: center;
    border: 1px solid #ccc;
    border-radius: 3px;
}

/* Confirmation message */
.confirmation-message {
    margin-top: 5px;
    font-size: 10px;
}

/* FTR Visualization Styles */
.ftr-visualization {
    margin-top: 10px;
    padding: 8px;
    background: #f5f5f5;
    border-radius: 4px;
    font-size: 11px;
}
.ftr-bar {
    height: 8px;
    background: #e0e0e0;
    border-radius: 4px;
    margin: 5px 0;
    overflow: hidden;
}
.ftr-fill {
    height: 100%;
    background: linear-gradient(90deg, #4caf50, #2e7d32);
    border-radius: 4px;
    transition: width 0.5s ease;
}
.ftr-legend {
    display: flex;
    justify-content: space-between;
    font-size: 9px;
    color: #666;
    margin-top: 3px;
}
.ftr-good { color: #4caf50; font-weight: bold; }
.ftr-poor { color: #f44336; font-weight: bold; }
.ftr-excellent { 
    color: #2e7d32; 
    font-weight: bold;
    animation: pulse 2s infinite;
}
@keyframes pulse {
    0% { opacity: 1; }
    50% { opacity: 0.7; }
    100% { opacity: 1; }
}

/* FTR Formula Display */
.ftr-formula {
    font-size: 10px;
    margin-top: 5px;
    padding: 3px;
    background: #e8f5e9;
    border-radius: 3px;
    text-align: center;
    font-style: italic;
}

/* SMS Modal Styles */
.sms-modal {
    display: none;
    position: fixed;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    background: rgba(0,0,0,0.5);
    z-index: 1000;
}
.sms-modal-content {
    position: absolute;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    background: white;
    padding: 20px;
    border-radius: 8px;
    width: 80%;
    max-width: 500px;
    max-height: 80%;
    overflow-y: auto;
}
.sms-modal-title {
    margin-top: 0;
    color: #0078D7;
    border-bottom: 1px solid #eee;
    padding-bottom: 10px;
}
.sms-input-group {
    margin-bottom: 15px;
}
.sms-input-group label {
    display: block;
    margin-bottom: 5px;
    font-weight: bold;
}
.sms-input {
    width: 100%;
    padding: 8px;
    border: 1px solid #ccc;
    border-radius: 4px;
    box-sizing: border-box;
}
.sms-textarea {
    width: 100%;
    height: 200px;
    padding: 10px;
    border: 1px solid #ccc;
    border-radius: 4px;
    font-family: monospace;
    font-size: 12px;
    resize: vertical;
    box-sizing: border-box;
}
.sms-char-count {
    color: #666;
    font-size: 12px;
    margin-top: 5px;
}
.sms-modal-buttons {
    display: flex;
    gap: 10px;
    justify-content: flex-end;
    margin-top: 20px;
}
.sms-btn {
    padding: 8px 16px;
    border: none;
    border-radius: 4px;
    cursor: pointer;
    font-weight: bold;
}
.sms-btn-copy {
    background: #6c757d;
    color: white;
}
.sms-btn-send {
    background: #17a2b8;
    color: white;
}
.sms-btn-close {
    background: #dc3545;
    color: white;
}
.sms-btn:hover {
    opacity: 0.9;
}
.sms-status {
    margin-top: 10px;
    padding: 10px;
    border-radius: 4px;
    display: none;
}
.sms-success {
    background: #d4edda;
    color: #155724;
    border: 1px solid #c3e6cb;
}
.sms-error {
    background: #f8d7da;
    color: #721c24;
    border: 1px solid #f5c6cb;
}
</style>
</head>
<body>

<!-- Auto-refresh notification -->
<div class="auto-refresh-notification" id="refreshNotification">
    Auto-refresh in: <span id="countdown">600</span>s
</div>

<!-- SMS Modal Dialog -->
<div id="smsModal" class="sms-modal">
    <div class="sms-modal-content">
        <h3 class="sms-modal-title">Share Summary via SMS</h3>
        
        <div class="sms-input-group">
            <label for="smsNumbers">Phone Numbers:</label>
            <input type="text" id="smsNumbers" class="sms-input" 
                   value="0716295330, 0711430243" placeholder="Enter phone numbers separated by commas">
            <small style="color: #666;">Enter phone numbers (e.g., 0716295330, 0711430243)</small>
        </div>
        
        <div class="sms-input-group">
            <label for="smsMessage">SMS Message:</label>
            <textarea id="smsMessage" class="sms-textarea" readonly></textarea>
            <div class="sms-char-count">Character count: <span id="charCount">0</span> (Max: 160 characters per SMS)</div>
        </div>
        
        <div class="sms-modal-buttons">
            <button id="copySmsBtn" class="sms-btn sms-btn-copy">📋 Copy Text</button>
            <button id="sendSmsBtn" class="sms-btn sms-btn-send">📱 Open SMS App</button>
            <button id="closeSmsModal" class="sms-btn sms-btn-close">Close</button>
        </div>
        
        <div id="smsStatus" class="sms-status"></div>
    </div>
</div>

<div class="date-picker">
    <label for="dateSelector">Select Date:</label>
    <input type="date" id="dateSelector" value="<?= $selectedDate ? $selectedDate : date('Y-m-d') ?>">
    <button id="goBtn">Go</button>
    <button id="liveBtn">Live View</button>
</div>

<?php if (!$selectedDate): ?>
    <h2><span class="live-indicator"></span>Press Plan vs Actual (LIVE)</h2>
<?php else: ?>
    <h2>Press Plan vs Actual (<?= $selectedDate ?>)</h2>
<?php endif; ?>

<!-- Summary Section -->
<div class="summary-section">
    <div class="summary-title">Production Summary</div>
    
    <!-- Overall Summary Cards -->
    <div class="summary-container">
        <div class="summary-card">
            <h3>Total Plan (kg)</h3>
            <div class="summary-value" id="total-plan">0</div>
            <div class="summary-label">All Presses</div>
        </div>
        <div class="summary-card">
            <h3>Total Actual (kg)</h3>
            <div class="summary-value" id="total-actual">0</div>
            <div class="summary-label">All Presses</div>
        </div>
        <div class="summary-card">
            <h3>Total Stencil Count</h3>
            <div class="summary-value" id="total-stencil-count"><?= $totalStencilCount ?></div>
            <div class="summary-label">All Stencils</div>
        </div>
        <div class="summary-card">
            <h3>Total Tyres 
                <span class="tooltip">ⓘ
                    <span class="tooltiptext">Total count of unique stencil numbers produced</span>
                </span>
            </h3>
            <div class="summary-value" id="total-stencils">0</div>
            <div class="summary-label">Unique Stencil Count</div>
        </div>
        <!-- FTR Card -->
        <div class="summary-card" style="background: linear-gradient(135deg, #e8f5e9 0%, #c8e6c9 100%);">
            <h3 style="color: #2e7d32;">FTR (First Time Right)
                
            </h3>
            <div class="summary-value" id="ftr-value" style="color: #2e7d32; font-size: 26px;">0%</div>
           
            
            <div id="ftr-visualization" class="ftr-visualization"></div>
        </div>
        <div class="summary-card">
            <h3>Total Defects</h3>
            <div class="summary-value" id="total-defects">0</div>
            <div class="summary-label">All Presses</div>
        </div>
        <div class="summary-card">
            <h3>Total Rejects</h3>
            <div class="summary-value" id="total-rejects">0</div>
            <div class="summary-label">All Presses</div>
        </div>
        <div class="summary-card">
            <h3>Total Loss (kg)</h3>
            <div class="summary-value" id="total-loss">0</div>
            <div class="summary-label">All Presses</div>
        </div>
    </div>
</div>

<!-- Button Container -->
<div class="button-container">
    <button class="btn-save" id="savePdfBtn">💾 Save Summary PDF</button>
    <button class="btn-save" id="threeHrBtn">📊 3 Hour Report</button>
    <button class="btn-save" id="excelBtn" style="background: #28a745;">📊 Download Excel Report</button>
    <button class="btn-save" id="smsBtn" style="background: #17a2b8;">📱 Share Summary via SMS</button>
    <button class="press-summary-toggle" id="pressSummaryBtn">📋 Show Press-wise Summary</button>
    <button class="press-summary-toggle" id="detailedSummaryBtn" style="background: #6f42c1;">📋 Show Detailed Summary</button>
</div>

<!-- Press-wise Summary Section (Hidden by default) -->
<div class="press-summary-section" id="pressSummarySection">
    <div class="summary-card">
        <h3>Press-wise Summary</h3>
        <table class="press-summary-table" id="pressSummaryTable">
            <thead>
                <tr>
                    <th>Press</th>
                    <th>Plan (kg)</th>
                    <th>Actual (kg)</th>
                    <th>Stencil Count</th>
                    <th>FTR %</th>
                    <th>Stencil Nos</th>
                    <th>Defects</th>
                    <th>Rejects</th>
                    <th>Loss (kg)</th>
                    <th>Loss Reasons</th>
                </tr>
            </thead>
            <tbody id="pressSummaryBody">
                <!-- Will be populated by JavaScript -->
            </tbody>
        </table>
    </div>
    
    <!-- Loss Reasons Summary -->
    <div class="loss-reasons-summary" id="lossReasonsSummary">
        <h3>Loss Reasons Summary</h3>
        <div id="lossReasonsList">
            <!-- Will be populated by JavaScript -->
        </div>
    </div>
</div>

<!-- Detailed Summary Section (Hidden by default) -->
<div class="detailed-summary-section" id="detailedSummarySection">
    <div class="summary-card">
        <h3>Detailed Stencil/Defect/Reject Summary</h3>
        <table class="detailed-summary-table" id="detailedSummaryTable">
            <thead>
                <tr>
                    <th>Press</th>
                    <th>Hour Slot</th>
                    <th>Stencil No</th>
                    <th>Defect</th>
                    <th>Reject</th>
                    <th>Plan (kg)</th>
                    <th>Actual (kg)</th>
                    <th>Loss (kg)</th>
                    <th>Loss Reason</th>
                </tr>
            </thead>
            <tbody id="detailedSummaryBody">
                <!-- Will be populated by JavaScript -->
            </tbody>
        </table>
    </div>
</div>

<table id="summaryTable">
<thead>
<tr>
    <th class="press-col">Press</th>
    <?php foreach ($orderedHours as $h):
        $start = str_pad($h, 2, '0', STR_PAD_LEFT).":00";
        $end = str_pad(($h+1)%24, 2, '0', STR_PAD_LEFT).":00";
    ?>
        <th class="slot-header"><?= "$start-$end" ?></th>
    <?php endforeach; ?>
</tr>
</thead>
<tbody>
<?php foreach ($pressData as $press => $hours): ?>
<tr>
    <td class="press-col"><?= $press ?></td>
    <?php foreach ($orderedHours as $h): 
        $actual = $hours[$h]['weight'] ?? 0;
        $stencils = $hours[$h]['stencils'] ?? [];
        $cellId = $press . '_' . $h;
    ?>
    <td class="<?= $actual > 0 ? 'actual-cell' : '' ?>" id="cell_<?= $cellId ?>">
        <div>Actual:<br><span class="actual" id="actual_<?= $cellId ?>"><?= $actual ?></span> kg</div>
        
        <!-- Plan input container (always present but visibility controlled by JS) -->
        <div class="plan-input-container" id="plan_container_<?= $cellId ?>">
            Plan:<br><input type="number" class="plan-input plan" min="0" step="0.01" id="plan_<?= $cellId ?>">
        </div>
        
        <!-- Loss display (only shown when there's plan data) -->
        <div class="loss-cell nloss" id="loss_<?= $cellId ?>" style="display: none;">No Loss</div>
        
        <!-- Loss Reason Container (shown after loss) -->
        <div class="loss-reason-container" id="loss_reason_<?= $cellId ?>">
            <select class="loss-reason-select" id="loss_reason_select_<?= $cellId ?>">
                <option value="">Select Loss Reason</option>
                <option value="සේවකයන් අඩුවීම">සේවකයන් අඩුවීම</option>
                <option value="මොල්ඩය මාරු කිරීමට ප්‍රමාදවීම">මොල්ඩය මාරු කිරීමට ප්‍රමාදවීම</option>
                <option value="බෑන්ඩ් නොමැති වීම">බෑන්ඩ් නොමැති වීම</option>
                <option value="මිල් යන්ත්‍රය ක්‍රියාවිරහිත වීම">මිල් යන්ත්‍රය ක්‍රියාවිරහිත වීම</option>
                <option value="කම්පවුන්ඩ් නොමැති වීම">කම්පවුන්ඩ් නොමැති වීම</option>
                <option value="ටයර් කිහිපයක් ආසන්න කාලවලදී නිෂ්පාදනයට සිදුවීම">ටයර් කිහිපයක් ආසන්න කාලවලදී නිෂ්පාදනයට සිදුවීම</option>
                <option value="පළමු ටයරයක් වීම">පළමු ටයරයක් වීම</option>
                <option value="කියුරින් කාඩ්පත ප්‍රමාද වීම">කියුරින් කාඩ්පත ප්‍රමාද වීම</option>
                <option value="මොල්ඩ් කැඩීයාම">මොල්ඩ් කැඩීයාම</option>
                <option value="පද්ධතියේ දෝෂයක් නිසා">පද්ධතියේ දෝෂයක් නිසා</option>
                <option value="සියලුම ප්‍රෙස් ඒකක සදහා එක් මිල යන්ත්‍රයකින් ටයර් නිපදවීමට සිදුවීම">සියලුම ප්‍රෙස් ඒකක සදහා එක් මිල යන්ත්‍රයකින් ඟයර් නිපදවීමට සිදුවීම</option>
                <option value="වෙනත් හේතු">වෙනත් හේතු</option>
            </select>
        </div>
        
        <!-- Stencil Select Container (shown when there's actual data) -->
        <?php if ($actual > 0 && !empty($stencils)): ?>
        <div class="stencil-select-container">
            <select class="stencil-select" id="stencil_<?= $cellId ?>" multiple style="height: 60px;">
                <?php foreach ($stencils as $stencil): ?>
                <option value="<?= $stencil ?>"><?= $stencil ?></option>
                <?php endforeach; ?>
            </select>
            <div class="multiple-select-hint">(Ctrl+Click for multiple selection)</div>
        </div>
        <?php endif; ?>
        
        <!-- Defect Select Container (hidden initially) -->
        <div class="defect-select-container" id="defect_container_<?= $cellId ?>" style="display: none;">
            <select class="defect-select" id="defect_<?= $cellId ?>">
                <option value="">Select Defect</option>
                <option value="NO">NO</option>
                <option value="Peak">Peak</option>
                <option value="Under Cure">Under Cure</option>
                <option value="Short Weight">Short Weight</option>
                <option value="Thick Flash">Thick Flash</option>
                <option value="Lug Damage">Lug Damage</option>
                <option value="Spew/Went hole block">Spew/Went hole block</option>
                <option value="Flow Mark">Flow Mark</option>
                <option value="Backgrinding">Backgrinding</option>
                <option value="Foreign Matters">Foreign Matters</option>
                <option value="Blow Hole">Blow Hole</option>
                <option value="Mould Mark">Mould Mark</option>
                <option value="Turn Mould">Turn Mould</option>
                <option value="Plate Damage">Plate Damage</option>
                <option value="Mold slip">Mold slip</option>
            </select>
        </div>
        
        <!-- Reject Select Container (hidden initially) -->
        <div class="reject-select-container" id="reject_container_<?= $cellId ?>" style="display: none;">
            <select class="reject-select" id="reject_<?= $cellId ?>">
                <option value="">Select Reject</option>
                <option value="A">A</option>
                <option value="R">R</option>
            </select>
        </div>
        
        <!-- OK Button Container (hidden initially) -->
        <div class="ok-button-container" id="ok_container_<?= $cellId ?>">
            <button class="ok-button" id="ok_<?= $cellId ?>">OK</button>
        </div>
    </td>
    <?php endforeach; ?>
</tr>
<?php endforeach; ?>
</tbody>
</table>

<script>
// ⭐ PRESS PLAN VALUES CONFIGURATION
const pressPlanValues = {
    'CP 102': 56.75,
    'CP 103': 56.75,
    'CP 104': 56.75,
    'CP 105': 56.75,
    'CP 106': 56.75,
    'CP 107': 4.125,
    'CP 152': 79.625,
    'CP 151': 79.625,
    'CP 153': 64.625,
    'CP 154': 64.625,
    'CP 155': 79.625,
    'CP 156': 79.625,
    'CP 157': 79.625,
    'CP 158': 79.625,
    'CP 159': 79.625,
    'CP 303': 98.375,
    'CP 304': 98.375,
    'CP 305': 98.375
};

// ⭐ AUTO-REFRESH COUNTDOWN
let countdown = 600; // 10 minutes in seconds
const countdownElement = document.getElementById('countdown');

function updateCountdown() {
    countdown--;
    countdownElement.textContent = countdown;
    
    if (countdown <= 0) {
        // Save all data before refresh
        saveAllData();
        // Reset countdown and refresh
        countdown = 600;
        location.reload();
    }
}

// Start countdown
setInterval(updateCountdown, 1000);

// ⭐ SAVE ALL DATA FUNCTION
function saveAllData() {
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        saveCellData(cellId);
    });
    console.log('All data saved before refresh');
}

// ⭐ PLAN INPUT VISIBILITY MANAGEMENT - Show only when Actual > 0
function managePlanInputVisibility() {
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
        const planContainer = cell.querySelector('.plan-input-container');
        const lossCell = cell.querySelector('.loss-cell');
        const lossReasonContainer = cell.querySelector('.loss-reason-container');
        
        // Show plan input and related elements ONLY when Actual > 0
        if (actual > 0) {
            if (planContainer) planContainer.style.display = 'block';
            if (lossCell) lossCell.style.display = 'block';
        } else {
            // When Actual is 0, hide plan input, loss display, and loss reason
            if (planContainer) planContainer.style.display = 'none';
            if (lossCell) lossCell.style.display = 'none';
            if (lossReasonContainer) lossReasonContainer.style.display = 'none';
            
            // Also clear any existing plan value
            const planInput = cell.querySelector('.plan');
            if (planInput) planInput.value = '';
        }
    });
}

// ⭐ AUTO-POPULATE PLAN VALUES BASED ON PRESS TYPE (Only when there's actual data)
function autoPopulatePlanValues() {
    let populatedCount = 0;
    
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const [press, hour] = cellId.split('_');
        
        const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
        const planInput = cell.querySelector('.plan');
        
        // Only proceed if there's actual data AND actual > 0
        if (actual > 0) {
            const currentPlanValue = parseFloat(planInput.value) || 0;
            
            // Only auto-populate if no existing plan value
            if (currentPlanValue === 0) {
                const defaultPlan = pressPlanValues[press];
                if (defaultPlan) {
                    planInput.value = defaultPlan;
                    populatedCount++;
                    
                    // Update loss calculation
                    updateLoss(cell);
                    
                    // Save to localStorage
                    saveCellData(cellId);
                }
            }
        } else {
            // Clear any plan value if actual is 0
            if (planInput) planInput.value = '';
        }
    });
    
    return populatedCount;
}

// ⭐ DATA PERSISTENCE FUNCTIONS
function saveCellData(cellId) {
    const plan = document.getElementById('plan_' + cellId)?.value || '';
    const stencilSelect = document.getElementById('stencil_' + cellId);
    const stencils = stencilSelect ? 
        Array.from(stencilSelect.selectedOptions).map(option => option.value) : [];
    const defect = document.getElementById('defect_' + cellId)?.value || '';
    const reject = document.getElementById('reject_' + cellId)?.value || '';
    const lossReason = document.getElementById('loss_reason_select_' + cellId)?.value || '';
    
    const cellData = {
        plan: plan,
        stencils: stencils, // Changed from stencil to stencils (array)
        defect: defect,
        reject: reject,
        lossReason: lossReason
    };
    
    // Save to localStorage with date prefix
    const dateKey = getCurrentDateKey();
    localStorage.setItem(dateKey + '_' + cellId, JSON.stringify(cellData));
    
    // Update summary after saving
    updateSummary();
}

function loadCellData(cellId) {
    const dateKey = getCurrentDateKey();
    const savedData = localStorage.getItem(dateKey + '_' + cellId);
    
    if (savedData) {
        const cellData = JSON.parse(savedData);
        const planInput = document.getElementById('plan_' + cellId);
        
        // Check if actual is 0 before loading plan
        const actualElement = document.getElementById('actual_' + cellId);
        const actual = actualElement ? parseFloat(actualElement.textContent) || 0 : 0;
        
        if (planInput && cellData.plan && actual > 0) {
            planInput.value = cellData.plan;
        } else if (planInput && actual === 0) {
            planInput.value = '';
        }
        
        // Load stencils if exist (multiple selection)
        const stencilSelect = document.getElementById('stencil_' + cellId);
        if (stencilSelect && cellData.stencils && cellData.stencils.length > 0) {
            // Clear previous selections
            Array.from(stencilSelect.options).forEach(option => {
                option.selected = false;
            });
            
            // Select saved stencils
            cellData.stencils.forEach(stencilValue => {
                const option = Array.from(stencilSelect.options).find(
                    opt => opt.value === stencilValue
                );
                if (option) {
                    option.selected = true;
                }
            });
            
            // Show defect container if stencils are selected
            document.getElementById('defect_container_' + cellId).style.display = 'block';
        }
        
        // Load defect if exists
        const defectSelect = document.getElementById('defect_' + cellId);
        if (defectSelect && cellData.defect) {
            defectSelect.value = cellData.defect;
            // Show reject container if defect is selected
            document.getElementById('reject_container_' + cellId).style.display = 'block';
        }
        
        // Load reject if exists
        const rejectSelect = document.getElementById('reject_' + cellId);
        if (rejectSelect && cellData.reject) {
            rejectSelect.value = cellData.reject;
        }
        
        // Load loss reason if exists AND actual > 0
        const lossReasonSelect = document.getElementById('loss_reason_select_' + cellId);
        if (lossReasonSelect && cellData.lossReason && actual > 0) {
            lossReasonSelect.value = cellData.lossReason;
        }
        
        // Update loss calculation and reason visibility
        updateLoss(document.getElementById('cell_' + cellId));
    }
}
function getCurrentDateKey() {
    const urlParams = new URLSearchParams(window.location.search);
    const dateParam = urlParams.get('date');
    return dateParam || 'live';
}

// ⭐ STENCIL SELECTION HANDLING (MULTIPLE)
function handleStencilChange(select) {
    const cellId = select.id.replace('stencil_', '');
    const defectContainer = document.getElementById('defect_container_' + cellId);
    
    // Get all selected stencils
    const selectedStencils = Array.from(select.selectedOptions).map(option => option.value);
    
    // Show defect dropdown when at least one stencil is selected
    if (selectedStencils.length > 0) {
        defectContainer.style.display = 'block';
    } else {
        defectContainer.style.display = 'none';
        // Also hide reject container if defect is cleared
        document.getElementById('reject_container_' + cellId).style.display = 'none';
        // Clear defect and reject values
        document.getElementById('defect_' + cellId).value = '';
        document.getElementById('reject_' + cellId).value = '';
    }
    
    saveCellData(cellId);
}

// ⭐ DEFECT SELECTION HANDLING
function handleDefectChange(select) {
    const cellId = select.id.replace('defect_', '');
    const rejectContainer = document.getElementById('reject_container_' + cellId);
    
    // Show reject dropdown when defect is selected
    if (select.value) {
        rejectContainer.style.display = 'block';
    } else {
        rejectContainer.style.display = 'none';
        // Clear reject value
        document.getElementById('reject_' + cellId).value = '';
    }
    
    saveCellData(cellId);
}

// ⭐ REJECT SELECTION HANDLING
function handleRejectChange(select) {
    const cellId = select.id.replace('reject_', '');
    const okContainer = document.getElementById('ok_container_' + cellId);
    
    // Show OK button when reject is selected
    if (select.value) {
        okContainer.style.display = 'block';
    } else {
        okContainer.style.display = 'none';
    }
    
    saveCellData(cellId);
}

// ⭐ OK BUTTON HANDLING
function handleOkButton(button) {
    const cellId = button.id.replace('ok_', '');
    const stencilSelect = document.getElementById('stencil_' + cellId);
    const selectedCount = stencilSelect ? Array.from(stencilSelect.selectedOptions).length : 0;
    
    // Hide all selection containers after OK is clicked
    document.getElementById('stencil_' + cellId).style.display = 'none';
    document.getElementById('defect_container_' + cellId).style.display = 'none';
    document.getElementById('reject_container_' + cellId).style.display = 'none';
    document.getElementById('ok_container_' + cellId).style.display = 'none';
    
    // Show confirmation message with count of selected stencils
    const cell = document.getElementById('cell_' + cellId);
    const confirmationDiv = document.createElement('div');
    confirmationDiv.className = 'confirmation-message';
    confirmationDiv.innerHTML = `<span style="color: green; font-size: 10px;">✓ ${selectedCount} Stencils Recorded</span>`;
    cell.appendChild(confirmationDiv);
    
    // Save the data
    saveCellData(cellId);
}

// ⭐ LOSS REASON SELECTION
function handleLossReasonChange(select) {
    const cellId = select.id.replace('loss_reason_select_', '');
    saveCellData(cellId);
}

// ⭐ UPDATE LOSS DISPLAY AND REASON VISIBILITY
function updateLoss(cell){
    const cellId = cell.id.replace('cell_', '');
    const planInput = cell.querySelector('.plan');
    const plan = parseFloat(planInput?.value) || 0;
    const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
    const lossCell = cell.querySelector('.loss-cell');
    const lossReasonContainer = cell.querySelector('.loss-reason-container');

    // Don't show anything if actual is 0
    if (actual === 0) {
        if (lossCell) lossCell.style.display = 'none';
        if (lossReasonContainer) lossReasonContainer.style.display = 'none';
        if (planInput) planInput.value = '';
        return;
    }
    
    // Only show loss calculation if there's a plan value
    if (plan > 0) {
        if (lossCell) lossCell.style.display = 'block';
        
        if(plan > actual){
            const lossAmount = plan - actual;
            if (lossCell) {
                lossCell.textContent = lossAmount.toFixed(2) + " kg";
                lossCell.classList.add('loss'); 
                lossCell.classList.remove('nloss');
            }
            
            // Show loss reason dropdown AFTER loss
            if (lossReasonContainer) lossReasonContainer.style.display = 'block';
        } else {
            if (lossCell) {
                lossCell.textContent = "No Loss";
                lossCell.classList.add('nloss'); 
                lossCell.classList.remove('loss');
            }
            
            // Hide loss reason dropdown
            if (lossReasonContainer) lossReasonContainer.style.display = 'none';
        }
    } else {
        if (lossCell) lossCell.style.display = 'none';
        if (lossReasonContainer) lossReasonContainer.style.display = 'none';
    }
    
    // Save data when updated
    saveCellData(cellId);
}

// ⭐ UPDATE FTR VISUALIZATION
function updateFTRVisualization(ftrPercentage, totalDefects, totalStencils) {
    const visualization = document.getElementById('ftr-visualization');
    if (!visualization) return;
    
    const nonDefectCount = totalStencils - totalDefects;
    
    visualization.innerHTML = `
        <div class="ftr-bar">
            <div class="ftr-fill" style="width: ${Math.min(ftrPercentage, 100)}%"></div>
        </div>
        <div class="ftr-legend">
            <span>${nonDefectCount} / ${totalStencils} non-defects</span>
            <span>Target: 95%</span>
        </div>
    `;
}

// ⭐ SUMMARY CALCULATION FUNCTIONS
function updateSummary() {
    const pressTotals = {};
    let totalPlan = 0;
    let totalActual = 0;
    let totalDefects = 0;
    let totalRejects = 0;
    let totalLoss = 0;
    
    // Object to track loss reasons across all presses
    const allLossReasons = {};
    
    // Array to track detailed stencil/defect/reject data
    const detailedData = [];
    
    // Initialize press totals
    document.querySelectorAll('.press-col').forEach(pressCell => {
        const press = pressCell.textContent.trim();
        pressTotals[press] = {
            plan: 0,
            actual: 0,
            uniqueStencils: new Set(), // Unique stencils
            stencilNos: [], // Store all stencil numbers
            defects: 0,
            rejects: 0,
            loss: 0,
            lossReasons: {} // Track loss reasons per press
        };
    });
    
    // Calculate totals for each cell
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const [press, hour] = cellId.split('_');
        
        const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
        const plan = parseFloat(cell.querySelector('.plan')?.value) || 0;
        const stencilSelect = document.getElementById('stencil_' + cellId);
        const stencils = stencilSelect ? 
            Array.from(stencilSelect.selectedOptions).map(option => option.value) : [];
        const defect = document.getElementById('defect_' + cellId)?.value || '';
        const reject = document.getElementById('reject_' + cellId)?.value || '';
        const lossReason = document.getElementById('loss_reason_select_' + cellId)?.value || '';
        
        // Calculate hour slot display
        const hourInt = parseInt(hour);
        const startHour = hourInt.toString().padStart(2, '0') + ':00';
        const endHour = ((hourInt + 1) % 24).toString().padStart(2, '0') + ':00';
        const hourSlot = `${startHour}-${endHour}`;
        
        // Add to detailed data if stencils are selected
        if (stencils.length > 0) {
            // Create a separate entry for each selected stencil
            stencils.forEach(selectedStencil => {
                detailedData.push({
                    press: press,
                    hourSlot: hourSlot,
                    stencil: selectedStencil,
                    defect: defect,
                    reject: reject,
                    plan: plan,
                    actual: actual,
                    loss: plan > actual ? (plan - actual).toFixed(2) : 0,
                    lossReason: lossReason
                });
            });
        }
        
        // Update press totals
        if (pressTotals[press]) {
            pressTotals[press].plan += plan;
            pressTotals[press].actual += actual;
            
            // Track unique stencils for unique count
            stencils.forEach(stencil => {
                if (stencil) {
                    pressTotals[press].uniqueStencils.add(stencil);
                    pressTotals[press].stencilNos.push(stencil);
                }
            });
            
            // Count defects and rejects
            // Note: "NO" defect should NOT be counted as a defect
            if (defect && defect !== "NO") {
                pressTotals[press].defects++;
                totalDefects++;
            }
            
            if (reject) {
                pressTotals[press].rejects++;
                totalRejects++;
            }
            
            // Calculate loss and track loss reasons
            if (plan > actual) {
                const loss = plan - actual;
                pressTotals[press].loss += loss;
                totalLoss += loss;
                
                // Track loss reason for this press
                if (lossReason && lossReason !== '') {
                    if (!pressTotals[press].lossReasons[lossReason]) {
                        pressTotals[press].lossReasons[lossReason] = 0;
                    }
                    pressTotals[press].lossReasons[lossReason] += loss;
                    
                    // Track loss reason globally
                    if (!allLossReasons[lossReason]) {
                        allLossReasons[lossReason] = 0;
                    }
                    allLossReasons[lossReason] += loss;
                }
            }
        }
        
        totalPlan += plan;
        totalActual += actual;
    });
    
    // Calculate total unique stencil count
    let totalStencilUniqueCount = 0;
    for (const press in pressTotals) {
        if (pressTotals[press].uniqueStencils) {
            totalStencilUniqueCount += pressTotals[press].uniqueStencils.size;
        }
    }
    
    // Calculate FTR based on the corrected formula:
    // FTR = (Total Stencil Count - Total Defects) × 100% / Total Stencil Count
    const totalStencilCount = <?= $totalStencilCount ?>;
    let ftrPercentage = 0;
    
    if (totalStencilCount > 0) {
        ftrPercentage = ((totalStencilCount - totalDefects) / totalStencilCount) * 100;
    }
    
    // Update FTR display
    const ftrValueElement = document.getElementById('ftr-value');
    ftrValueElement.textContent = ftrPercentage.toFixed(2) + "%";
    
    // Add visual indicator based on FTR value
    if (ftrPercentage >= 95) {
        ftrValueElement.className = "summary-value ftr-excellent";
        ftrValueElement.innerHTML = ftrPercentage.toFixed(2) + "% <span style='font-size:12px'>⭐</span>";
    } else if (ftrPercentage >= 85) {
        ftrValueElement.className = "summary-value ftr-good";
        ftrValueElement.textContent = ftrPercentage.toFixed(2) + "%";
    } else {
        ftrValueElement.className = "summary-value ftr-poor";
        ftrValueElement.textContent = ftrPercentage.toFixed(2) + "%";
    }
    
    // Update FTR visualization with correct formula
    updateFTRVisualization(ftrPercentage, totalDefects, totalStencilCount);
    
    // Update overall summary cards
    document.getElementById('total-plan').textContent = totalPlan.toFixed(2);
    document.getElementById('total-actual').textContent = totalActual.toFixed(2);
    // Total Stencil Count is already set from PHP and doesn't change
    document.getElementById('total-stencils').textContent = totalStencilUniqueCount; // Unique stencil count
    document.getElementById('total-defects').textContent = totalDefects;
    document.getElementById('total-rejects').textContent = totalRejects;
    document.getElementById('total-loss').textContent = totalLoss.toFixed(2);
    
    // Update press-wise summary table
    const pressSummaryBody = document.getElementById('pressSummaryBody');
    pressSummaryBody.innerHTML = '';
    
    for (const press in pressTotals) {
        const row = document.createElement('tr');
        
        // Format stencil numbers for display (show all stencils)
        const stencilNosText = pressTotals[press].stencilNos.length > 0 
            ? [...new Set(pressTotals[press].stencilNos)].join(', ') // Use Set to remove duplicates
            : '-';
        
        // Calculate press-level FTR using the corrected formula
        const pressStencilCount = pressTotals[press].stencilNos.length;
        const pressDefects = pressTotals[press].defects;
        const pressFTR = pressStencilCount > 0 ? 
            ((pressStencilCount - pressDefects) / pressStencilCount * 100).toFixed(2) : "0.00";
        
        // Format loss reasons for display
        const lossReasonsText = Object.keys(pressTotals[press].lossReasons).length > 0 
            ? Object.entries(pressTotals[press].lossReasons)
                .map(([reason, amount]) => `${reason}: ${amount.toFixed(2)}kg`)
                .join('; ')
            : '-';
        
        row.innerHTML = `
            <td>${press}</td>
            <td>${pressTotals[press].plan.toFixed(2)}</td>
            <td>${pressTotals[press].actual.toFixed(2)}</td>
            <td>${pressTotals[press].uniqueStencils.size}</td>
            <td>${pressFTR}%</td>
            <td style="text-align: left; max-width: 300px; font-size: 11px;">${stencilNosText}</td>
            <td>${pressTotals[press].defects}</td>
            <td>${pressTotals[press].rejects}</td>
            <td>${pressTotals[press].loss.toFixed(2)}</td>
            <td style="text-align: left; max-width: 300px; font-size: 11px;">${lossReasonsText}</td>
        `;
        pressSummaryBody.appendChild(row);
    }
    
    // Update detailed summary table
    updateDetailedSummary(detailedData);
    
    // Update loss reasons summary
    updateLossReasonsSummary(allLossReasons);
}

// ⭐ UPDATE DETAILED SUMMARY TABLE
function updateDetailedSummary(detailedData) {
    const detailedSummaryBody = document.getElementById('detailedSummaryBody');
    detailedSummaryBody.innerHTML = '';
    
    if (detailedData.length === 0) {
        const row = document.createElement('tr');
        row.innerHTML = '<td colspan="9" style="text-align: center;">No stencil data available</td>';
        detailedSummaryBody.appendChild(row);
        return;
    }
    
    // Sort detailed data by press and hour slot
    detailedData.sort((a, b) => {
        if (a.press !== b.press) return a.press.localeCompare(b.press);
        return a.hourSlot.localeCompare(b.hourSlot);
    });
    
    detailedData.forEach(item => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${item.press}</td>
            <td>${item.hourSlot}</td>
            <td>${item.stencil}</td>
            <td>${item.defect || '-'}</td>
            <td>${item.reject || '-'}</td>
            <td>${item.plan.toFixed(2)}</td>
            <td>${item.actual.toFixed(2)}</td>
            <td>${item.loss}</td>
            <td style="text-align: left; max-width: 200px; font-size: 11px;">${item.lossReason || '-'}</td>
        `;
        detailedSummaryBody.appendChild(row);
    });
}

// ⭐ UPDATE LOSS REASONS SUMMARY
function updateLossReasonsSummary(lossReasons) {
    const lossReasonsList = document.getElementById('lossReasonsList');
    
    if (Object.keys(lossReasons).length === 0) {
        lossReasonsList.innerHTML = '<p>No loss reasons recorded</p>';
        return;
    }
    
    let html = '';
    for (const [reason, amount] of Object.entries(lossReasons)) {
        html += `
            <div class="loss-reason-item">
                <strong>${reason}:</strong> ${amount.toFixed(2)} kg
            </div>
        `;
    }
    lossReasonsList.innerHTML = html;
}

// ⭐ PRESS SUMMARY TOGGLE FUNCTIONALITY
function togglePressSummary() {
    const pressSummarySection = document.getElementById('pressSummarySection');
    const pressSummaryBtn = document.getElementById('pressSummaryBtn');
    
    if (pressSummarySection.style.display === 'none' || pressSummarySection.style.display === '') {
        pressSummarySection.style.display = 'block';
        pressSummaryBtn.textContent = '📋 Hide Press-wise Summary';
        pressSummaryBtn.style.background = '#dc3545';
    } else {
        pressSummarySection.style.display = 'none';
        pressSummaryBtn.textContent = '📋 Show Press-wise Summary';
        pressSummaryBtn.style.background = '#28a745';
    }
}

// ⭐ DETAILED SUMMARY TOGGLE FUNCTIONALITY
function toggleDetailedSummary() {
    const detailedSummarySection = document.getElementById('detailedSummarySection');
    const detailedSummaryBtn = document.getElementById('detailedSummaryBtn');
    
    if (detailedSummarySection.style.display === 'none' || detailedSummarySection.style.display === '') {
        detailedSummarySection.style.display = 'block';
        detailedSummaryBtn.textContent = '📋 Hide Detailed Summary';
        detailedSummaryBtn.style.background = '#dc3545';
    } else {
        detailedSummarySection.style.display = 'none';
        detailedSummaryBtn.textContent = '📋 Show Detailed Summary';
        detailedSummaryBtn.style.background = '#6f42c1';
    }
}

// ⭐ SMS SHARING FUNCTIONS
function formatSummaryForSMS() {
    // Get summary data
    const totalPlan = document.getElementById('total-plan').textContent;
    const totalActual = document.getElementById('total-actual').textContent;
    const totalStencils = document.getElementById('total-stencil-count').textContent;
    const ftrValue = document.getElementById('ftr-value').textContent;
    const totalDefects = document.getElementById('total-defects').textContent;
    const totalRejects = document.getElementById('total-rejects').textContent;
    const totalLoss = document.getElementById('total-loss').textContent;
    
    // Get date information
    const selectedDate = document.getElementById('dateSelector').value || 'Live View';
    const currentTime = new Date().toLocaleTimeString('en-GB', { 
        hour: '2-digit', 
        minute: '2-digit',
        hour12: false 
    });
    
    // Format SMS message
    let smsMessage = `📊 PRODUCTION SUMMARY\n`;
    smsMessage += `Date: ${selectedDate}\n`;
    smsMessage += `Time: ${currentTime}\n`;
    smsMessage += `------------------------\n`;
    smsMessage += `Plan: ${totalPlan} kg\n`;
    smsMessage += `Actual: ${totalActual} kg\n`;
    smsMessage += `Stencils: ${totalStencils}\n`;
    smsMessage += `FTR: ${ftrValue}\n`;
    smsMessage += `Defects: ${totalDefects}\n`;
    smsMessage += `Rejects: ${totalRejects}\n`;
    smsMessage += `Loss: ${totalLoss} kg\n`;
    smsMessage += `------------------------\n`;
    smsMessage += `Generated from Press Dashboard`;
    
    return smsMessage;
}

function showSMSModal() {
    // Format the SMS message
    const smsMessage = formatSummaryForSMS();
    
    // Update the modal textarea
    document.getElementById('smsMessage').value = smsMessage;
    
    // Update character count
    const charCount = smsMessage.length;
    document.getElementById('charCount').textContent = charCount;
    
    // Show modal
    document.getElementById('smsModal').style.display = 'block';
}

function closeSMSModal() {
    document.getElementById('smsModal').style.display = 'none';
    // Clear status messages
    const smsStatus = document.getElementById('smsStatus');
    smsStatus.style.display = 'none';
    smsStatus.className = 'sms-status';
}

function copySMSText() {
    const smsText = document.getElementById('smsMessage').value;
    
    // Use Clipboard API if available
    if (navigator.clipboard && window.isSecureContext) {
        navigator.clipboard.writeText(smsText)
            .then(() => {
                showSMSStatus('SMS text copied to clipboard!', 'success');
            })
            .catch(err => {
                console.error('Failed to copy: ', err);
                fallbackCopy(smsText);
            });
    } else {
        fallbackCopy(smsText);
    }
}

function fallbackCopy(text) {
    // Fallback method for older browsers
    const textArea = document.createElement('textarea');
    textArea.value = text;
    textArea.style.position = 'fixed';
    textArea.style.left = '-999999px';
    textArea.style.top = '-999999px';
    document.body.appendChild(textArea);
    textArea.focus();
    textArea.select();
    
    try {
        document.execCommand('copy');
        showSMSStatus('SMS text copied to clipboard!', 'success');
    } catch (err) {
        console.error('Fallback copy failed: ', err);
        showSMSStatus('Failed to copy text. Please select and copy manually.', 'error');
    }
    
    document.body.removeChild(textArea);
}

function sendSMS() {
    const phoneNumbers = document.getElementById('smsNumbers').value;
    const smsText = document.getElementById('smsMessage').value;
    
    // Validate phone numbers
    const numbers = phoneNumbers.split(',')
        .map(num => num.trim())
        .filter(num => num.length > 0);
    
    if (numbers.length === 0) {
        showSMSStatus('Please enter at least one phone number.', 'error');
        return;
    }
    
    // Format numbers for SMS (remove leading zeros and add country code for Sri Lanka)
    const formattedNumbers = numbers.map(num => {
        // Remove any non-digit characters
        const cleanNum = num.replace(/\D/g, '');
        
        // Check if number starts with 0 (Sri Lankan mobile numbers)
        if (cleanNum.startsWith('0') && cleanNum.length === 10) {
            return '94' + cleanNum.substring(1);
        }
        
        // If already in international format, return as is
        if (cleanNum.startsWith('94') && cleanNum.length === 11) {
            return cleanNum;
        }
        
        // Return original if format is unclear
        return cleanNum;
    });
    
    // Create SMS links for each number
    const smsLinks = formattedNumbers.map(num => {
        const encodedText = encodeURIComponent(smsText);
        return `sms:${num}?body=${encodedText}`;
    });
    
    // Open SMS for the first number
    window.open(smsLinks[0], '_blank');
    
    // Show status message with all numbers
    showSMSStatus(`SMS prepared for ${numbers.join(', ')}. Opening SMS app...`, 'success');
    
    // Close modal after a short delay
    setTimeout(() => {
        closeSMSModal();
    }, 3000);
}

function showSMSStatus(message, type) {
    const smsStatus = document.getElementById('smsStatus');
    smsStatus.textContent = message;
    smsStatus.className = `sms-status sms-${type}`;
    smsStatus.style.display = 'block';
    
    // Auto-hide after 5 seconds
    setTimeout(() => {
        smsStatus.style.display = 'none';
    }, 5000);
}

// ⭐ EXCEL DOWNLOAD FUNCTIONALITY (UPDATED FOR CORRECTED FTR FORMULA)
function downloadExcelReport() {
    // Create workbook
    const wb = XLSX.utils.book_new();
    
    // Prepare data for main summary sheet
    const summaryData = [];
    
    // Add headers
    summaryData.push(["Press", "Hour Slot", "Plan (kg)", "Actual (kg)", "Loss (kg)", "Loss Reason", "Stencil Nos", "Defect", "Reject"]);
    
    // Add data rows
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const [press, hour] = cellId.split('_');
        
        // Calculate hour slot
        const hourInt = parseInt(hour);
        const startHour = hourInt.toString().padStart(2, '0') + ':00';
        const endHour = ((hourInt + 1) % 24).toString().padStart(2, '0') + ':00';
        const hourSlot = `${startHour}-${endHour}`;
        
        const plan = document.getElementById('plan_' + cellId)?.value || "0";
        const actual = cell.querySelector('.actual').textContent.trim();
        const loss = cell.querySelector('.loss-cell').textContent.trim();
        const lossReason = document.getElementById('loss_reason_select_' + cellId)?.value || "";
        const stencilSelect = document.getElementById('stencil_' + cellId);
        const stencils = stencilSelect ? 
            Array.from(stencilSelect.selectedOptions).map(option => option.value).join(", ") : "";
        const defect = document.getElementById('defect_' + cellId)?.value || "";
        const reject = document.getElementById('reject_' + cellId)?.value || "";
        
        summaryData.push([
            press,
            hourSlot,
            parseFloat(plan) || 0,
            parseFloat(actual) || 0,
            loss.includes("kg") ? parseFloat(loss) : 0,
            lossReason,
            stencils,
            defect,
            reject
        ]);
    });
    
    // Create worksheet
    const ws = XLSX.utils.aoa_to_sheet(summaryData);
    
    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, "Production Summary");
    
    // Create press-wise summary sheet
    const pressSummaryData = [["Press", "Plan (kg)", "Actual (kg)", "Stencil Count", "FTR %", "Defects", "Rejects", "Loss (kg)"]];
    
    const pressTotals = {};
    
    // Calculate press totals
    document.querySelectorAll('.press-col').forEach(pressCell => {
        const press = pressCell.textContent.trim();
        pressTotals[press] = {
            plan: 0,
            actual: 0,
            stencilCount: 0,
            defects: 0,
            rejects: 0,
            loss: 0
        };
    });
    
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const [press, hour] = cellId.split('_');
        
        const plan = parseFloat(document.getElementById('plan_' + cellId)?.value) || 0;
        const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
        const stencilSelect = document.getElementById('stencil_' + cellId);
        const stencils = stencilSelect ? 
            Array.from(stencilSelect.selectedOptions).map(option => option.value) : [];
        const defect = document.getElementById('defect_' + cellId)?.value || "";
        const reject = document.getElementById('reject_' + cellId)?.value || "";
        
        if (pressTotals[press]) {
            pressTotals[press].plan += plan;
            pressTotals[press].actual += actual;
            pressTotals[press].stencilCount += stencils.length;
            
            // Count defects (excluding "NO" defect)
            if (defect && defect !== "NO") {
                pressTotals[press].defects++;
            }
            
            if (reject) pressTotals[press].rejects++;
            if (plan > actual) pressTotals[press].loss += (plan - actual);
        }
    });
    
    // Add press summary data with corrected FTR formula
    for (const press in pressTotals) {
        const pressFTR = pressTotals[press].stencilCount > 0 ? 
            ((pressTotals[press].stencilCount - pressTotals[press].defects) / pressTotals[press].stencilCount * 100).toFixed(2) : "0.00";
        
        pressSummaryData.push([
            press,
            pressTotals[press].plan.toFixed(2),
            pressTotals[press].actual.toFixed(2),
            pressTotals[press].stencilCount,
            pressFTR,
            pressTotals[press].defects,
            pressTotals[press].rejects,
            pressTotals[press].loss.toFixed(2)
        ]);
    }
    
    const pressWs = XLSX.utils.aoa_to_sheet(pressSummaryData);
    XLSX.utils.book_append_sheet(wb, pressWs, "Press Summary");
    
    // Calculate overall FTR using corrected formula for FTR report
    const totalStencilCount = <?= $totalStencilCount ?>;
    let totalDefects = 0;
    
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const defect = document.getElementById('defect_' + cellId)?.value || '';
        // Only count as defect if it's not "NO"
        if (defect && defect !== "NO") {
            totalDefects++;
        }
    });
    
    const ftrPercentage = totalStencilCount > 0 ? 
        ((totalStencilCount - totalDefects) / totalStencilCount * 100).toFixed(2) : "0.00";
    
    // Add FTR report sheet with corrected formula
    const ftrData = [
        ["First Time Right (FTR) Report"],
        ["Generated Date", new Date().toLocaleDateString()],
        ["Generated Time", new Date().toLocaleTimeString()],
        [],
        ["Formula: FTR = (Total Stencil Count - Total Defects) × 100% / Total Stencil Count"],
        ["Where: Defects exclude 'NO' defect entries"],
        [],
        ["Total Stencil Count", totalStencilCount],
        ["Total Defects", totalDefects],
        ["Non-Defect Stencils", totalStencilCount - totalDefects],
        ["FTR Percentage", ftrPercentage + "%"],
        [],
        ["Interpretation:"],
        ["≥ 95%", "Excellent"],
        ["85% - 94.99%", "Good"],
        ["< 85%", "Needs Improvement"]
    ];
    
    const ftrWs = XLSX.utils.aoa_to_sheet(ftrData);
    XLSX.utils.book_append_sheet(wb, ftrWs, "FTR Report");
    
    // Generate and download Excel file
    const fileName = `Production_Report_${getCurrentDateKey()}_${new Date().toISOString().slice(0,10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
}

// ⭐ INITIALIZE PAGE
function initializePage() {
    // Load saved data for all cells
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        loadCellData(cellId);
    });
    
    // Manage plan input visibility based on actual data AND saved data
    managePlanInputVisibility();
    
    // Auto-populate plan values for cells with actual data
    const populatedCount = autoPopulatePlanValues();
    console.log(`Auto-populated ${populatedCount} plan values`);
    
    // Set up event listeners for plan inputs
    document.querySelectorAll('.plan').forEach(input => {
        input.addEventListener('input', () => updateLoss(input.closest('td')));
    });
    
    // Set up event listeners for stencil selects (multiple)
    document.querySelectorAll('.stencil-select').forEach(select => {
        select.addEventListener('change', function() {
            handleStencilChange(this);
        });
    });
    
    // Set up event listeners for defect selects
    document.querySelectorAll('.defect-select').forEach(select => {
        select.addEventListener('change', function() {
            handleDefectChange(this);
        });
    });
    
    // Set up event listeners for reject selects
    document.querySelectorAll('.reject-select').forEach(select => {
        select.addEventListener('change', function() {
            handleRejectChange(this);
        });
    });
    
    // Set up event listeners for OK buttons
    document.querySelectorAll('.ok-button').forEach(button => {
        button.addEventListener('click', function() {
            handleOkButton(this);
        });
    });
    
    // Set up event listeners for loss reason selects
    document.querySelectorAll('.loss-reason-select').forEach(select => {
        select.addEventListener('change', function() {
            handleLossReasonChange(this);
        });
    });
    
    // Color actual values if > 0
    document.querySelectorAll('.actual').forEach(item => {
        const val = parseFloat(item.textContent.trim());
        if(val > 0){
            item.classList.add('actual-positive');
        }
    });
    
    // Initialize summary
    updateSummary();
    
    // Set up press summary toggle
    document.getElementById('pressSummaryBtn').addEventListener('click', togglePressSummary);
    
    // Set up detailed summary toggle
    document.getElementById('detailedSummaryBtn').addEventListener('click', toggleDetailedSummary);
    
    // Set up Excel download button
    document.getElementById('excelBtn').addEventListener('click', downloadExcelReport);
    
    // Set up SMS button
    document.getElementById('smsBtn').addEventListener('click', showSMSModal);
    
    // Set up SMS modal buttons
    document.getElementById('copySmsBtn').addEventListener('click', copySMSText);
    document.getElementById('sendSmsBtn').addEventListener('click', sendSMS);
    document.getElementById('closeSmsModal').addEventListener('click', closeSMSModal);
    
    // Close modal when clicking outside
    document.getElementById('smsModal').addEventListener('click', function(e) {
        if (e.target === this) {
            closeSMSModal();
        }
    });
}

// ⭐ DATE SELECTOR FUNCTIONALITY
document.getElementById("goBtn").addEventListener("click", function() {
    const selectedDate = document.getElementById("dateSelector").value;
    if (selectedDate) {
        window.location.href = "?date=" + selectedDate;
    }
});

document.getElementById("liveBtn").addEventListener("click", function() {
    window.location.href = window.location.pathname;
});

// ⭐ SAVE SUMMARY PDF (UPDATED WITH CORRECTED FTR FORMULA)
document.getElementById("savePdfBtn").addEventListener("click", function () {
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "landscape" });

    const rows = [];
    const table = document.getElementById("summaryTable");
    const hours = [...table.querySelectorAll("thead th")].slice(1).map(h=>h.textContent.trim());

    table.querySelectorAll("tbody tr").forEach(row=>{
        const press = row.querySelector(".press-col").textContent.trim();
        row.querySelectorAll("td").forEach((cell,i)=>{
            if(i===0) return;
            const stencilSelect = cell.querySelector('.stencil-select');
            const stencils = stencilSelect ? 
                Array.from(stencilSelect.selectedOptions).map(option => option.value).join(", ") : "-";
            const defect = cell.querySelector('.defect-select')?.value || '-';
            const reject = cell.querySelector('.reject-select')?.value || '-';
            const lossReason = cell.querySelector('.loss-reason-select')?.value || '';
            rows.push([
                press,
                hours[i-1],
                cell.querySelector('.plan')?.value || "0",
                cell.querySelector('.actual').textContent.trim(),
                cell.querySelector('.loss-cell').textContent.trim(),
                lossReason || "-",
                stencils,
                defect,
                reject
            ]);
        });
    });

    // Calculate FTR for PDF using corrected formula
    const totalStencilCount = <?= $totalStencilCount ?>;
    let totalDefects = 0;
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const defect = document.getElementById('defect_' + cellId)?.value || '';
        // Only count as defect if it's not "NO"
        if (defect && defect !== "NO") {
            totalDefects++;
        }
    });
    
    const ftrPercentage = totalStencilCount > 0 ? 
        ((totalStencilCount - totalDefects) / totalStencilCount * 100).toFixed(2) : "0.00";

    // Add title with FTR
    doc.setFontSize(16);
    doc.text("Production Summary Report", 14, 10);
    
    // Add FTR info with formula
    doc.setFontSize(10);
    doc.text(`FTR: ${ftrPercentage}% (Formula: (${totalStencilCount} - ${totalDefects}) / ${totalStencilCount} × 100%)`, 
        14, 20);

    doc.autoTable({
        startY: 30,
        head:[["Press","Hour Slot","Plan","Actual (kg)","Loss","Loss Reason","Stencil Nos","Defect","Reject"]],
        body:rows,
        styles:{fontSize:8},
        headStyles:{fillColor:[0,120,215]}
    });

    doc.save("Press_Production_Summary.pdf");
});

// ⭐ 3 HOUR SUMMARY REPORT PDF (UPDATED WITH CORRECTED FTR FORMULA)
document.getElementById("threeHrBtn").addEventListener("click", function () {
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "landscape" });

    const threeHourSlots = [
        { label: "07:00-10:00", hours: [7,8,9] },
        { label: "10:00-13:00", hours: [10,11,12] },
        { label: "13:00-16:00", hours: [13,14,15] },
        { label: "16:00-19:00", hours: [16,17,18] },
        { label: "19:00-22:00", hours: [19,20,21] },
        { label: "22:00-01:00", hours: [22,23,0] },
        { label: "01:00-04:00", hours: [1,2,3] },
        { label: "04:00-07:00", hours: [4,5,6] },
    ];

    const rows = [];
    const table = document.getElementById("summaryTable");

    table.querySelectorAll("tbody tr").forEach(row => {
        const press = row.querySelector(".press-col").textContent.trim();

        threeHourSlots.forEach(slot => {
            let totalPlan = 0, totalActual = 0, totalLoss = 0;
            let stencilList = [];
            let defectList = [];
            let rejectList = [];
            let lossReasonList = [];

            slot.hours.forEach(h => {
                const colIndex = (h >= 7 ? h - 6 : h + 18);
                const cell = row.children[colIndex];
                if(cell){
                    const plan = parseFloat(cell.querySelector('.plan')?.value) || 0;
                    const actual = parseFloat(cell.querySelector('.actual').textContent) || 0;
                    const stencilSelect = cell.querySelector('.stencil-select');
                    const stencils = stencilSelect ? 
                        Array.from(stencilSelect.selectedOptions).map(option => option.value) : [];
                    const defect = cell.querySelector('.defect-select')?.value || "";
                    const reject = cell.querySelector('.reject-select')?.value || "";
                    const lossReason = cell.querySelector('.loss-reason-select')?.value || "";

                    totalPlan += plan;
                    totalActual += actual;

                    stencils.forEach(stencil => {
                        if(stencil && stencil !== '-') stencilList.push(stencil);
                    });
                    // Only add to defect list if it's not "NO"
                    if(defect && defect !== '-' && defect !== "NO") defectList.push(defect);
                    if(reject && reject !== '-') rejectList.push(reject);
                    if(lossReason) lossReasonList.push(lossReason);
                }
            });

            if(totalPlan > totalActual){
                totalLoss = totalPlan - totalActual;
            }

            rows.push([
                press,
                slot.label,
                totalPlan.toFixed(2),
                totalActual.toFixed(2),
                totalLoss > 0 ? totalLoss.toFixed(2) + " kg" : "No Loss",
                lossReasonList.length > 0 ? [...new Set(lossReasonList)].join(", ") : "-",
                stencilList.length > 0 ? [...new Set(stencilList)].join(", ") : "-",
                defectList.length > 0 ? [...new Set(defectList)].join(", ") : "-",
                rejectList.length > 0 ? [...new Set(rejectList)].join(", ") : "-"
            ]);
        });
    });

    // Calculate FTR for 3-hour report using corrected formula
    const totalStencilCount = <?= $totalStencilCount ?>;
    let totalDefects = 0;
    document.querySelectorAll('td[id^="cell_"]').forEach(cell => {
        const cellId = cell.id.replace('cell_', '');
        const defect = document.getElementById('defect_' + cellId)?.value || '';
        // Only count as defect if it's not "NO"
        if (defect && defect !== "NO") {
            totalDefects++;
        }
    });
    
    const ftrPercentage = totalStencilCount > 0 ? 
        ((totalStencilCount - totalDefects) / totalStencilCount * 100).toFixed(2) : "0.00";

    // Add title with FTR
    doc.setFontSize(16);
    doc.text("3-Hour Production Report", 14, 10);
    
    // Add FTR info
    doc.setFontSize(10);
    doc.text(`Overall FTR: ${ftrPercentage}% (${totalStencilCount - totalDefects}/${totalStencilCount} non-defects)`, 14, 20);

    doc.autoTable({
        startY: 30,
        head: [["Press", "3-Hour Slot", "Plan (kg)", "Actual (kg)", "Loss", "Loss Reason", "Stencils", "Defects", "Rejects"]],
        body: rows,
        styles:{ fontSize: 8 },
        headStyles:{ fillColor: [255,102,0] }
    });

    doc.save("Press_3_Hour_Report.pdf");
});

// Initialize the page when DOM is loaded
document.addEventListener('DOMContentLoaded', initializePage);

// Save data before page unload
window.addEventListener('beforeunload', function() {
    saveAllData();
});
</script>

</body>
</html>