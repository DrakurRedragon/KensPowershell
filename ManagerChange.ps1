$users = Import-Csv -Path "C:\temp\managerchange.csv"
foreach ($user in $users)
{
    $manager = get-aduser -filter "Mail -like '$($user.managermail)'"
    $usern = get-aduser -filter "Mail -like '$($user.usermail)'"
    set-aduser  -identity $usern.DistinguishedName -manager $manager.DistinguishedName
    Write-output "'$($usern.Name)' has had their manager changed to '$($manager.Name)'"
}