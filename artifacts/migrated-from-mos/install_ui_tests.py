from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer');s=Path(__file__).parent;p=r/'tools/MosVideoUiTests';p.mkdir(exist_ok=True)
(p/'Program.cs').write_bytes((s/'MosVideoUiTests.cs').read_bytes())
(p/'MosVideoUiTests.csproj').write_text('<Project Sdk="Microsoft.NET.Sdk"><PropertyGroup><OutputType>Exe</OutputType><TargetFramework>net8.0-windows</TargetFramework><UseWindowsForms>true</UseWindowsForms><ImplicitUsings>enable</ImplicitUsings></PropertyGroup><ItemGroup><ProjectReference Include="../../MosTrainer/MosTrainer.csproj" /></ItemGroup></Project>','utf-8')
