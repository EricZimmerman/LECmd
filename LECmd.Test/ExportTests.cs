using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Resources;
using FluentAssertions;
using NUnit.Framework;

namespace LECmd.Test;

/// <summary>Runs the built LECmd.dll as users do and checks the exported files and the exit code</summary>
public class ExportTests
{
    //Timeline Explorer layouts and users' scripts depend on these positions: new columns go at the end
    private const string CsvHeader =
        "SourceFile,SourceCreated,SourceModified,SourceAccessed,TargetCreated,TargetModified,TargetAccessed,FileSize," +
        "RelativePath,WorkingDirectory,FileAttributes,HeaderFlags,DriveType,VolumeSerialNumber,VolumeLabel,LocalPath," +
        "NetworkPath,CommonPath,Arguments,TargetIDAbsolutePath,TargetMFTEntryNumber,TargetMFTSequenceNumber,MachineID," +
        "MachineMACAddress,MACVendor,TrackerCreatedOn,ExtraBlocksPresent,Name,IconLocation,ShowWindow," +
        "EnvironmentVariables,VolumeDroid,FileDroid,VolumeDroidBirth,FileDroidBirth,Anomalies";

    private static readonly string EnvLnk = Path.Combine(TestContext.CurrentContext.TestDirectory, "TestFiles", "local.file.env.test");

    private string _out;

    [SetUp]
    public void SetUp()
    {
        _out = Path.Combine(Path.GetTempPath(), "LECmd.Test", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_out);
    }

    [TearDown]
    public void TearDown()
    {
        Directory.Delete(_out, true);
    }

    private static int Run(params string[] args)
    {
        var psi = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
        psi.ArgumentList.Add(typeof(CsvOut).Assembly.Location);
        foreach (var a in args.Append("--co").Append("false"))
        {
            psi.ArgumentList.Add(a);
        }

        using var p = Process.Start(psi)!;
        var output = p.StandardOutput.ReadToEndAsync();
        p.StandardError.ReadToEnd();
        p.WaitForExit();
        TestContext.Out.WriteLine(output.Result);
        return p.ExitCode;
    }

    [Test]
    public void Export_keeps_columns_and_values()
    {
        var csvDir = Path.Combine(_out, "csv");

        Run("-f", EnvLnk, "-q", "--csv", csvDir, "--json", Path.Combine(_out, "json")).Should().Be(0);

        var lines = File.ReadAllLines(Directory.GetFiles(csvDir, "*.csv").Single());
        lines.Should().HaveCount(2);
        lines[0].Should().Be(CsvHeader);
        lines[1].Should().Contain(@",C:\WINDOWS\system32\WindowsPowerShell\v1.0\powershell.exe,")
            .And.Contain(",nana-home,00:12:3f:2c:d1:e5,DELL,2006-10-10 19:22:17,");

        File.ReadAllLines(Directory.GetFiles(Path.Combine(_out, "json"), "*.json").Single()).Should().HaveCount(1);
    }

    [Test]
    public void Damaged_file_exits_0()
    {
        var bad = Path.Combine(_out, "bad.lnk");
        File.WriteAllBytes(bad, new byte[] { 0x4C, 0, 0, 0, 1, 2, 3, 4, 5 });

        Run("-f", bad, "-q").Should().Be(0);
    }

    [Test]
    public void Unwritable_output_keeps_the_others_and_exits_1()
    {
        //a file where the JSON folder should be: creating that folder fails on every platform
        var notAFolder = Path.Combine(_out, "file");
        File.WriteAllText(notAFolder, "");
        var csvDir = Path.Combine(_out, "csv");

        Run("-f", EnvLnk, "-q", "--csv", csvDir, "--json", notAFolder, "--html", notAFolder).Should().Be(1);

        File.ReadAllLines(Directory.GetFiles(csvDir, "*.csv").Single()).Should().HaveCount(2);
    }

    [Test]
    public void Mac_list_keeps_non_ASCII_vendor_names()
    {
        //MACs.txt is UTF-8 (Resources.resx says so): read as Windows-1252, IEEE names such as this one are garbled
        var macs = new ResourceManager("LECmd.Properties.Resources", typeof(CsvOut).Assembly).GetString("MACs");

        macs.Should().Contain("04208A\t\u6d59\u6c5f\u8def\u5ddd\u79d1\u6280\u6709\u9650\u516c\u53f8");
    }
}
