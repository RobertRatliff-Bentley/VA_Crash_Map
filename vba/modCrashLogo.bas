Attribute VB_Name = "modCrashLogo"
Option Explicit
Option Private Module
' Virginia Roadway Crash Map (VBA) - VDOT logo for the form header (JPEG, 264x71, embedded as base64).

Private Function LogoBase64() As String
    Dim s As String
    s = s & "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAQDAwMDAgQDAwMEBAQFBgoGBgUFBgwICQcKDgwPDg4MDQ0PERYTDxAVEQ0NExoTFRcY"
    s = s & "GRkZDxIbHRsYHRYYGRj/2wBDAQQEBAYFBgsGBgsYEA0QGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgYGBgY"
    s = s & "GBgYGBgYGBj/wAARCABHAQgDASIAAhEBAxEB/8QAHQABAAMBAQADAQAAAAAAAAAAAAYICQcFAQMEAv/EAEYQAAECBAIECAkJCAMB"
    s = s & "AAAAAAECAwAEBQYHERIhMWEIExhBUXWB0hciN0JWcZKUsxQyOFeRobLB0RYjNkNScoKVFTN0Yv/EABwBAAIDAQEBAQAAAAAAAAAA"
    s = s & "AAAFAwYHAgQBCP/EADkRAAEDAgEIBwYGAwEAAAAAAAEAAgMEBREGEiExQWFxwRQiNFGBkbETFTKh0fAWUlNUouEzNXKC/9oADAMB"
    s = s & "AAIRAxEAPwC7V53lTrNonyub/ezDmaZeWSci4fyA5zFea/iJdVwTS1zFUeYZJzTLyyi2hI6NW3tzjod5Yc3reFyzVWcekWGgeLlp"
    s = s & "d185pbGzYkgE7dvPHKrgtet2xPCWrEktgq1oXtQsblDUYoF/qq57j1XNiGrZjvPHYCtPyYordGwdZr5jpOo4bhw2kL7KXeNzUebE"
    s = s & "xI1mbQoHWlThUlXrSdRjv+HmIcveMiqVmkol6qwnNxpPzXE/1p/Mc0Vkj0qBWpu3rilavJKydYWFZZ6lDnSdxGY7YWWq8S0UoxcS"
    s = s & "zaOY3pxerDBcITmtAkGo8ju9FcKIjdOKFhWTVW6bdVyS1LmnWw8ht9C/GQSRmCEkHWDEgo9VlK3Q5WqyS9JiYbC09I6Qd4OYPqjl"
    s = s & "XCPwv8IuFLszTmNOuUgKmpPRHjOpy/eNf5AZjekdMa3bxBPKwSuwY7aN+o8FiNeZ4I3+zb127Du1jipPRcaMLrhr0tRaNedPm5+a"
    s = s & "VoMsJ0wVqyzyGaQM9UTyMk5Kcm6XVJefknly81LOpdadQclIWk5gjeCI0zwjxClMS8K6dcjSkJmyniJ5lP8AKfSBpj1HUoblCHV8"
    s = s & "sYoGtkiJLToOOwpNZr0a5zo5AA4aRhtCnMIQiuKwL889PSlMpkxUahMNy8rLNqeeecOSUISMyonoAEc95QODfp7TfZc7scs4X2Jf"
    s = s & "/D2nLYeUuYynKoA/PFB1olwfFQf71D7E74rrgThs5iZi7J02YaUqkyeU3UV83FJPzM+lZyT6iTzRZ7fY4pKQ1dU4tGsYYahx79ir"
    s = s & "ldepY6oUtM0OO/v/AK2q/wDWMRrKt+1afctauCXkqVUNH5LNOpWEu6SSpOQyz1pBOsRHeUDg36e032XO7HMeGc2hnBq32mkJQhFW"
    s = s & "SlKUjIABhzICKZUSi1G4rikqHSGOPnp15LDDWkE6S1HIDM6h2xNarDT1lN0iRxGk92oeChud8npKj2DGg6u/b4rRvlA4N+ntN9lz"
    s = s & "uw5QODfp7TfZc7sU25L2NXooj35jvw5L2NXoo378x34m9yWr9z/Jqi98XP8Ab/xcroSuO2EM48lpm/6OFKOQ41wtD7VACJxTqrTK"
    s = s & "vJibpVQlZ6XOx2WdS6k9qSRGcVY4PmMNEk1zU3ZE860gFSlSikTBAH/y2on7oh9Aui6bKrvy636vP0mdaVkriVlGsailadhG4gx9"
    s = s & "OTFPO0mkmxPgfTUvgyjqIXAVUOHmPVasQjheAGPrOKEougXAhmUuWWb4whvxW5xsbVoHMoc6e0aswOiYqXFN2ngxctwSCtCblJFx"
    s = s & "TC/6XD4qVdhUD2RV5qGaGo6NIMHYgeaskVbFLB0hhxbhj5JcWKuHVp1BUhcF40qSm0/Ol1PaTif7kpzI7Y8XlA4N+ntN9lzuxmy+"
    s = s & "+9MzLkxMOrddcUVrcWSpSlE5kknaSY6zL8GXGWalGpli1kKadQlxB+WsDMEZjz98Wx+TVFA0dImIJ3geWKq7Moqydx9hDiBuJ9Fc"
    s = s & "3lA4N+ntN9lzuw5QODfp7TfZc7sU25L2NXooj31jvw5L2NXooj31jvxF7ktX7n+TVL74uf7f+LlcnlA4N+ntN9lzux+6lY04VVuo"
    s = s & "IkadfVHcmHDoobce4oqPQNMDMxSjkvY0+iiPfWO/HK6vSp6hV+co1TZ4mdk3ly77ekFaK0kgjMajrHNEsWTlBPiIZyTuIPoopMoK"
    s = s & "6HAzQ4DeCPVap3BcdEtW3nq5cFRakKeyUhyYdzKU6RCRsBOskCITygcG/T2m+y53Y4zaQuvFrgDTlu09CqnWZabTItBxwIUtttxt"
    s = s & "wZqUQNSFZaz5ojjnJexq9FEe+sd+F9JZqPrsq5s1zXEawMQMNOle+qu1WMx9NFnNc0HUTp7tCuTygcG/T2m+y53YcoHBv09pvsud"
    s = s & "2Kbcl7Gr0UR76x345hX6DU7YuadoFZlxLz8k6WX2gsL0VDmzBIPZDGHJy3TnNimLjuLTyXglv9fCMZYQBvBHNaMcoHBv09pvsud2"
    s = s & "HKBwb9Pab7Lndihtj4R37iNTJqftGjJnpeVdDLqzMNt6KiM8slKGeqJTyXsavRRHvrHfjiSwWyNxY+fAjYS36LqO+XGRocyDEHuD"
    s = s & "vqroyGOeE1TqstTZC96e/NTLqWWWkhzNa1HJIGaeckQip1jcHHF6jYmW/VqhbKGpSUqMu+8v5YydFCXAVHIKzOoGEJLlQ0lO9op5"
    s = s & "M4HeD6Jzbq2qnaTPHmkbiPVXzjyrioFPuWgP0qothTbg8VeXjNq5lJ3iPVhCGSNsjSx4xBTuKV8TxIw4Eaiqd1yjzVBuCapM6nJ6"
    s = s & "XcKCeZQ5iNxGR7Y8+O841Wj8tpbd0STWb8sA3MhI1qbz1K7Dq9R3RwaMpulAaKodEdWscPvQtustybcaVsw16jx2/VdfwUu75LUH"
    s = s & "LVnXcmpglyVJPzV86e0a/WN8d1imMrMvSc61Nyzim3WlhaFp2pIOYMWusy5WbrtGWqrZSHiNB9A8xwbR6jtG4xbMl7j7SM0rzpbq"
    s = s & "4f16Kj5Z2n2MorYx1XaDx7/H14qj3Cfwu/YTFBVdpkvoUSuKU+2EjxWX9rje7WdIblZc0ODBif8AsLimmh1OZ0KLXCmXd0j4rL/8"
    s = s & "tzdrOidys+aLmYrYfyWJWF1RtmZCEzC08bJvq/kvp+Yr1eadyjGZdRp89Rq1NUyoMLlpyUeUy80rUpC0nIj7RG42ipZdKF1LN8QG"
    s = s & "B5H72hYTdad9srG1MOonEcwtaY82v1yn21a8/X6s8GZKRYU+8s8yUjPIbzsA6THNODticMR8JGBPP6dbpWjKT2kfGcyHiO/5JGs/"
    s = s & "1BUcn4YeJfFy0phlS5jx3NGcqZSdidrTR7fHI3IioU1qkkrehu1g6eA2/RWqouccdH0puojRx7vqqx31d9Sv7ESp3TUiS/PPFSG8"
    s = s & "8w0gakIG4JAHZF8uDnhmMOsIpdc8wEVqraM5OkjJSAR+7a/xSdY6VKirPBjwyN+Yroq9Rl9Oi0MpmX9IeK67n+6b36wVHcnLnjQW"
    s = s & "HuU9c1gbQxaAMMeQ5+SSZOUbnl1bLpJxw5nl5qtXDS8kFB64HwXIq3gv9IKzutpf8Yi0nDS8kFB64HwXIq3gv9IKzutpf8YhjZP9"
    s = s & "S7g5eC8/7Rv/AJWnMIQjPFfUyirfC5wtpT9n+EmlSjcvUZR1DdQLachMNLOilaulSVFIz5wdewRaSOYcId2WZ4M92KmctFUshCcx"
    s = s & "n4xdQE/flDK0TvhrI3MOsgeBOCX3SBk1LIHjUCfELPmybnm7NxCpFzyTikOyMyh06PnIzyUn1FJI7Y0Gx5fbmuC9dMyyrSbdkELQ"
    s = s & "ekFaCIzb86NDsT0OtcCSfbfBDqaDKpWDtBAazi35QRt6TSybc7D5hVSxSO6NUs2ZuPyKzwjWK3/4Tpn/AJGvwCMnY1jt/wDhOmf+"
    s = s & "Rr8Ajz5YfDF48l6Mk/il8Oa9GEIRRlc18ZCMvcWPLpd/W818VUahxl5ix5dbv64mviqi35If5pOA9VVMq/8ADHx5K3XA18hNQ64d"
    s = s & "+E1FiYrtwNfITUOuHfhNRYmEl67dLxTmz9ii4L4Owxmhjv8ASPvDrFf5RpgdhjM/Hf6R94dYr/KHOSPaJP8AnmEpyq7OzjyKsjwK"
    s = s & "fJzcvWSPhCLPxWDgU+Tm5eskfCEWfhTfu3y8eQTOydhj4cykIQhQmqQhCBC+uYl2ZqUdlphtLjTqShaFDUpJGRBiqV72w9al4TNN"
    s = s & "UFFgnjJdw+e2dnaNh3gxbGIFiraQuS0FTcq1pT8iC61kNa0ecj7sxvG+EGUNu6XT57B126RvG0Kz5LXboNVmPPUfoO47D97FWiOg"
    s = s & "4T3cbdu0SM27oyE+Q2vM6kL81X35Hcd0c+2HKAJBzEZ5S1L6aVszNYWq1tJHWQOgk1OH2fBXUim/C+wt+RVRjE2jy2TE0Uy9USga"
    s = s & "ku5ZIdP9wGiT0gdMWOwtu0XLZ6GJl3Sn5IBp7M61p81faBkd4PTEluW36bdVpVC3awyHpKeYUw6nnAOwjoIORB6QI2uxXcRPjq4v"
    s = s & "hOvhtHEeoX5+v1ncRJRy/E3Vx2HgfQrOPBrFCawpxHRXktOTMg80pidlEKyLqDrGWerMKAIPrHPEXrtZrN839N1id05qqVWa0tBA"
    s = s & "zJUs5JQkdA1JA6AI/RfdnVOwsQanatVSeOk3SlLmWQdbOtCxuUkgx3Dgj4ZftBfDt/VSX0qfR1aEoFDU7NEbd+gDn6ynojT6manp"
    s = s & "o3V4GJIGnv7h4/epZpTw1FRI2hJ0AnR3d/l961aLBvDuXwzwnp9vhKDPrHyifdT576gNLXzhOpI3JifwhGWTTOmkdI84k6VpkMTY"
    s = s & "mCNg0DQq1cNLyQUHrgfBcireC/0grO62l/xiLScNLyQULrgfBcilEjPTlMqLFQp009KzTCw40+ysoW2obCCNYMaFk/H7S2Zg25wV"
    s = s & "DvrxHcc87M0rWyEZe+FrE/6wbk/2Lvej+VYsYnLToqxAuQjrF3vQn/CE36g+aa/iuH9M/Jaezc7J0+UXNT00zKsIGa3X1hCEjeTq"
    s = s & "EUz4T+OtFu6mt2DZs2mdkEPB6fn2/wDrdUn5raD5yQdZVsJAy2RXGp3DcFcXp1it1Goqzzzm5hbv4iY9izsNb3vypNylsW9OTYUc"
    s = s & "lTBQUMt71OHxR9ucM6DJ6GgeKiokxzfABL66/TVrDTwMwx8SV9uF1mTV/YsUa2pdlS235hK5lQGYbYSdJxR/xB7SBzxfjH1CW+DL"
    s = s & "djaEhKUySQAOYBxEfhwPwRpmEtvuPPutz9wTiQJudSnxUJ28U3nrCc9p2qOvmAEwxLtp+8MI7htqVIEzPSTjbOewuZZoB/yAhJdL"
    s = s & "syqronNPUYRp8RiU4ttrfTUUjXDrvB0eGgLLWNYrf/hOmf8Aka/AIynqNOn6TU36dU5R6Um2Flt1l5BStChtBBiTN4rYmNMoaav6"
    s = s & "40IQkJSlNQdAAAyAHjRZ71an3JrPZuAwx+eCrdnujbe5+e0nHD5YrUSEZe+FrE/6wbk/2Lveh4WsT/rBuT/Yu96EH4Qm/UHzTz8V"
    s = s & "w/pn5LUKMvMWPLrd/XE18VUfPhaxQ+sG5P8AYu96ItMzE7VKm7NzTz03NzLhW464orW4tR1knaSSYdWSyvt73Pe4HEYaEnvF4ZXs"
    s = s & "axjSMCrxcDXyE1Drh34TUWJjkHBqs2pWXgHIytYlVSs9PPuT7jCxktsLyCAoHYdFKTlzZx1+KPdpGyVkrmnEYlXS1xujpI2uGnAI"
    s = s & "dhjM/Hf6R94dYr/KNMDsMZn47/SPvDrFf5Q8yR7RJ/zzCTZVdnZx5FWR4FPk5uXrJHwhFn4rBwKfJzcvWSPhCLPwpv3b5ePIJnY+"
    s = s & "wx8OZSEIQoTVIQhAhIQhAhVpxWtH9m7vVNyrWjT54l1rIakK85HYTmNxHREBi2V7WwzddoTFMUEh8DjJdZ8xwbOw7D64qlMS70rN"
    s = s & "uS0w2pt1tRQtChkUkHIgxmeUFu6JUZzB1HaRx2hbBktdunUuY89dmg7xsP3tXvWRdT9o3YxUkBS5c/u5hoH56Dt7RqI9UWnp1Skq"
    s = s & "tTGahT5hD8u8nSQtB2/od0U1j3bevC4LYeKqRUHGUKOa2VZKQr1pOrt2x3Zb4aDGOQYsPmFHlDk4LlhNEc2QaNOojf8AVWVrtg2T"
    s = s & "c9RTULitSkVSaQgNJfm5VDiwkEkJzI2Zk/bHpUahUa3aSil0GlylNkkKKky8q0G0Ak5k5DnMQnDK5LsuwTNTrCmG6e0OLbS0zo8a"
    s = s & "5znPoA+87o6NGiUteauBr2k5p1A/RZXW27oNQ6J+GeNZH1SEIRKvOvJr9sW7dMi3J3JRJGqy7S+NQ1OMpdSlWRGkAefIkdsR/wAD"
    s = s & "2Ff1eW37g3+kTaESsqJWDBriBxUT4I3nFzQTwUJ8D2Ff1eW37g3+kBg/hWDmMPbb9wb/AEibQjvpc/5z5lc9Fh/IPIKMyOHVg006"
    s = s & "UhZVvy525tyDQP26MSNtptloNtNpQhOoJSMgOyP7hET5Hv0uOKkbG1nwjBIQhHC7Xi1qz7UuNQVX7bpNTUNQXOSiHVDtIzjw/A9h"
    s = s & "X9Xlt+4N/pE2hEzaiVgwa4gcSonQROOLmg+ChPgewr+ry2/cG/0h4HsK/q8tv3Bv9Im0I66XP+c+ZXPRYfyDyChPgewr+ry2/cG/"
    s = s & "0j06Th/Y1BmRM0W0KHIPg5h2Xkm0LB3KAzESOEcuqZnDBzyfEr62niacQ0eQSEIRCpkiJ1HC/Dqr1V+p1SyKFOTkwvjHph+TQtbi"
    s = s & "ukkjWYlkI7ZI+M4sJHBcPjY8YPGPFeRQLVtu1ZV6WtuhSFJZeXxjjcmwlpK1ZZZkDaco9eEI+OcXHOccSvrWhowaMAkIQjldJCEI"
    s = s & "EJCEIEJHMsQsKm7lml1iiuNy9RV/2tr1Ie358yvuO7bCEeWso4quP2UwxH3qXsoK+ehlE0DsD67iuNTVjXNJza5d+QSlaDkRxyD+"
    s = s & "cSy1sG63U5pqZram5GR+coJWlbix0DLMD1n7DCEVWhsFK+dwfiQNmP8ASutxynrGUzXMwBdtw3bMSu+U6nSdJpbNOkGEsyzKdFCE"
    s = s & "8w/M74/VCEXNrQ0BoGgKgOcXEuccSUhCEfVykIQgQkIQgQkIQgQkIQgQkIQgQkIQgQkIQgQkIQgQkIQgQkIQgQkIQgQv/9k="
    LogoBase64 = s
End Function

' Writes the logo to the user's temp folder (once) and returns its path; "" when unavailable.
Public Function LogoFile() As String
    Dim path As String, node As Object, bytes() As Byte, f As Integer
    On Error GoTo Failed
    path = Environ$("TEMP") & "\va_crash_map_vdot_logo.jpg"
    If Len(Dir$(path)) = 0 Then
        Set node = CreateObject("MSXML2.DOMDocument.6.0").createElement("b64")
        node.DataType = "bin.base64"
        node.text = LogoBase64()
        bytes = node.nodeTypedValue
        f = FreeFile
        Open path For Binary Access Write As #f
        Put #f, , bytes
        Close #f
    End If
    LogoFile = path
    Exit Function
Failed:
    LogoFile = ""
End Function
