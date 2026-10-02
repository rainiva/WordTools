import json
import os
import subprocess
from pathlib import Path

import pytest

COMMON = Path(__file__).resolve().parents[1] / 'ps' / 'Matrix.Common.ps1'


def run_build(tmp_path, kind, dotnet, common=COMMON):
    project = tmp_path / 'WordTools' / 'WordTools.csproj'
    project.parent.mkdir(parents=True, exist_ok=True)
    project.write_text('<Project Sdk="Microsoft.NET.Sdk"><PropertyGroup><TargetFramework>net8.0</TargetFramework></PropertyGroup></Project>', encoding='utf-8')
    (project.parent / 'Probe.cs').write_text('public class BuildProbe { public int Value => 42; }', encoding='utf-8')
    quote = lambda p: "'" + str(p).replace("'", "''") + "'"
    call = ('Invoke-MatrixWordToolsRebuild -RepoRoot ' + quote(tmp_path) if kind == 'product'
            else 'Invoke-MatrixE2ERebuild -ProjectPath ' + quote(project))
    script = tmp_path / 'probe.ps1'
    script.write_text('[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)\n. ' + quote(common) + '\n' + call + ' -Configuration Release | ConvertTo-Json -Compress\n', encoding='utf-8')
    env = dict(os.environ, WORDTOOLS_MATRIX_DOTNET=str(dotnet))
    for name in ['CustomAfterMicrosoftCommonTargets', 'TargetFrameworkRootPath', 'AutomaticallyUseReferenceAssemblyPackages']:
        env.pop(name, None)
    if Path(dotnet).is_file():
        restore = subprocess.run([str(dotnet), 'restore', str(project), '--ignore-failed-sources'], env=env, capture_output=True, text=True, encoding='utf-8', errors='replace')
        assert restore.returncode == 0, restore.stdout + restore.stderr
    result = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script)], env=env, capture_output=True, text=True, encoding='utf-8', errors='strict')
    assert result.returncode == 0, result.stderr
    return json.loads(result.stdout), project


@pytest.mark.parametrize('kind', ['product', 'e2e'])
def test_matrix_rejects_missing_explicit_toolchain(tmp_path, kind):
    result, _ = run_build(tmp_path, kind, tmp_path / 'missing-dotnet.exe')
    assert result['exit_code'] == 127


@pytest.mark.integration
@pytest.mark.parametrize('kind', ['product', 'e2e'])
def test_matrix_explicit_sdk_really_compiles(tmp_path, kind):
    dotnet = os.environ.get('WORDTOOLS_MATRIX_DOTNET')
    if not dotnet or not Path(dotnet).is_file():
        pytest.skip('Explicit matrix SDK executable is not configured.')
    result, project = run_build(tmp_path, kind, dotnet)
    assert result['exit_code'] == 0, result['output']
    assert result['build_tool'] == ('dotnet-msbuild' if kind == 'product' else 'dotnet-build')
    assert result['build_tool_path'] == dotnet
    assert (project.parent / 'bin/Release/net8.0/WordTools.dll').is_file()
