@{
    SchemaVersion = 1
    Name = 'docx-tools'
    DisplayName = 'DOCX Tools'
    InstallFacts = @(
        @{ Kind = 'ReleaseBinary'; Path = 'dist\docxtool.exe'; Asset = 'docxtool.exe' }
    )
    CheckFacts = @(
        @{ Kind = 'Executable'; Path = 'dist\docxtool.exe'; Args = @('--help') }
    )
    ProfileFacts = @(
        @{ Kind = 'Executable'; Name = 'docxtool'; Path = 'dist\docxtool.exe' }
    )
}
