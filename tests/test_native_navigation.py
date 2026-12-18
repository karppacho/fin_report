import os
import subprocess
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory


# Load only the navigation functions. All UI elements, waits and clicks below
# belong to the fixture. The live browser entry point never runs.
HARNESS = r"""
param($source, $scenario)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$ast = [System.Management.Automation.Language.Parser]::ParseFile($source, [ref]$null, [ref]$null)
foreach ($name in 'Activate-OpenedReport','Open-Report') {
    $definition = $ast.Find({ param($n)
        $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name
    }, $false)
    if (!$definition) { throw "Missing production function: $name" }
    . ([scriptblock]::Create($definition.Extent.Text))
}

$report = 'Отчет по разделам баланса по ТС'
$suffix = 'ДатаОкончания_i0'
$label = [pscustomobject]@{ Current = [pscustomobject]@{ Name = $report } }
$id = if ($scenario -eq 'foreign') { 'form4_close' } else { 'openedCell_cmd_fedeadde-8765-4321-bcde-987654321abc' }
$parent = [pscustomobject]@{ Current = [pscustomobject]@{ AutomationId = $id } }
$walker = [pscustomobject]@{}
$walker | Add-Member ScriptMethod GetParent { param($node)
    if (![object]::ReferenceEquals($node, $label)) { throw 'Unexpected tab label' }
    $script:parents++
    return $parent
}
$fixtureAction = [pscustomobject]@{}
$fixtureAction | Add-Member ScriptMethod Invoke {
    $script:invoked++
    $script:active = $true
}
$parent | Add-Member ScriptMethod TryGetCurrentPattern { param($pattern,$result)
    if ($pattern -ne [System.Windows.Automation.InvokePattern]::Pattern) { throw 'Unexpected UI pattern' }
    $script:queried++
    if ($scenario -eq 'fallback') { return $false }
    $result.Value = $fixtureAction
    return $true
}
function ById($id) { if ($id -eq 'openedCell') { $id } }
function ByName($root,$name) { if ($root -eq 'openedCell' -and $name -eq $report) { $label } }
function Press($node) {
    if (![object]::ReferenceEquals($node, $label)) { throw 'Clicked outside the tab label' }
    $script:pressed++
    # Reproduce Chromium: the text click can be a no-op on an invokable tab.
    if ($scenario -eq 'fallback') { $script:active = $true }
}
function Header($name) { if ($active -and $name -eq $report) { 'VW_page2headerTopLine' } }
function Form($marker) { if ($active -and $marker -eq $suffix) { 'form6' } }
function Wait-For($test,$description) {
    $value = & $test
    if (!$value) { throw $description }
    return $value
}

$parents = $queried = $invoked = $pressed = 0
$active = $false
try {
    $form = Open-Report $report 'Отчеты' $suffix
} catch {
    if ($scenario -eq 'foreign' -and $parents -eq 1 -and ($queried + $invoked + $pressed) -eq 0) { exit 0 }
    throw
}
if ($scenario -eq 'foreign') { throw 'A foreign parent was accepted' }
if ($form -ne 'form6' -or $parents -ne 1 -or $queried -ne 1) { throw 'Requested form was not confirmed' }
if ($scenario -eq 'invoke' -and ($invoked -ne 1 -or $pressed -ne 0)) { throw 'Tab was not invoked exactly once' }
if ($scenario -eq 'fallback' -and ($invoked -ne 0 -or $pressed -ne 1)) { throw 'Expected a single fallback click' }
"""


@unittest.skipUnless(os.name == "nt", "Windows UI Automation")
class NativeNavigationTests(unittest.TestCase):
    def test_open_report_activates_the_matching_tab(self):
        source = Path(__file__).resolve().parents[1] / "existing_chrome.ps1"
        with TemporaryDirectory() as temp:
            fixture = Path(temp) / "navigation.ps1"
            fixture.write_text(HARNESS, encoding="utf-8-sig")
            for scenario in ("invoke", "fallback", "foreign"):
                with self.subTest(scenario=scenario):
                    result = subprocess.run(
                        ["powershell.exe", "-NoProfile", "-NonInteractive", "-File", str(fixture),
                         str(source), scenario],
                        capture_output=True, timeout=20, creationflags=subprocess.CREATE_NO_WINDOW,
                    )
                    self.assertEqual(result.returncode, 0, result.stderr.decode("oem", errors="replace"))
