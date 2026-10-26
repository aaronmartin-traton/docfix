@{
    SchemaVersion = 1
    Name = 'docx-tools'
    DisplayName = 'DOCX Tools'
    InstallFacts = @(
        @{ Kind = 'BunApp'; Path = '.' }
    )
    CheckFacts = @(
        @{ Kind = 'Executable'; Path = 'dist\docxtool.exe'; Args = @('--help') }
    )
    ProfileFacts = @(
        @{ Kind = 'Executable'; Name = 'docxtool'; Path = 'dist\docxtool.exe' }
    )
}
