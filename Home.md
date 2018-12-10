Connexion RDP sur document Excel

Activation du mode développeur dans Excel (Fichier/Options/personnaliser le ruban | cocher le mode développeur)

Création d'une macro (utilisation de la doc : https://docs.microsoft.com/en-us/previous-versions/windows/it-pro/windows-server-2008-R2-and-2008/cc753907(v=ws.10))
--------------------------
Sub test()
 
Dim RetVal As Variant

prg = "c:\windows\system32\mstsc.exe /v:192.168.0.3 /admin"

RetVal = Shell(prg, 1)

End Sub
--------------------------
/v: correspond à l'adresse du PC cible (mettre l'ip pour chaque PC dans le tableau Excel)


Affectation de la macro

	Developpeur/Insérer/choisir (bouton...)
		Clic droit sur le bouton, affecter une macro, et choisir la macro réalisé plus tôt

