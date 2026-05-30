# Laboratorium II - biblioteka EPPlus
## Autor:
Adam Sieheń

Nr albumu: 38242

ININ4(hybryda) PR1.1 (dla różnic programowych)

RealRP – Programowanie .NET – z_sem3_TGoluch

WSB Merito Gdańsk

## Krok 1 (10%) Pobranie, kompilacja i uruchomienie testów biblioteki EPPlus

Status: pobranie i kompilacja wykonane poprawnie po instalacji .NET 10 SDK; uruchomienie testów zostało zainicjowane, ale testy nie zwróciły podsumowania (zatrzymanie na etapie "Testing").

Wykonane czynności:

1. Pobranie kodu z repozytorium:

```powershell
git clone https://github.com/EPPlusSoftware/EPPlus.git EPPlus
```

Wynik: repozytorium zostało poprawnie sklonowane do katalogu `EPPlus`.

2. Weryfikacja środowiska .NET:

```powershell
dotnet --info
```

Wynik: potwierdzono instalację .NET SDK 10.0.300 (oraz runtime 10.0.8).

3. Próba kompilacji rozwiązania:

```powershell
cd EPPlus/src
dotnet build EPPlus.sln -c Release
```

Wynik: kompilacja zakończona powodzeniem.

Podsumowanie kompilacji:

```text
Kompiluj zakończono powodzeniem, z ostrzeżeniami w liczbie: 392 w 86,2s
```

4. Próba uruchomienia testów jednostkowych:

```powershell
dotnet test EPPlusTest/EPPlus.Test.csproj -c Release -f net8.0 --no-build
```

Wynik: testy zostały uruchomione i wykonanie doszło do etapu:

```text
EPPlus.Test net8.0  Testing (~140-150s)
```

W obserwowanych próbach nie zostało zwrócone końcowe podsumowanie (`Passed/Failed/Total`), dlatego przebieg testów uznano za niezakończony (zatrzymanie podczas wykonywania).

Wniosek dla kroku 1:

- Kod EPPlus został pobrany poprawnie.
- Kompilacja biblioteki działa po instalacji .NET 10 SDK.
- Testy jednostkowe uruchamiają się, ale na tym stanowisku nie udało się uzyskać finalnego raportu testów (zatrzymanie na etapie "Testing").

## Krok 2 (10%) Implementacja aplikacji konsolowej

### 2a Top-level statements + deklaracja zgodności języka

Status: wykonano.

Wykonane czynności:

1. Aplikacja została zaimplementowana z wykorzystaniem top-level statements.

Dowód: kod startowy aplikacji znajduje się bezpośrednio w [TermGUItmp/Program.cs](TermGUItmp/Program.cs), bez klasy `Program` i metody `Main`.

2. W pliku projektu dodano deklarację wersji języka C#:

Plik: [TermGUItmp/TermGUItmp.csproj](TermGUItmp/TermGUItmp.csproj)

```xml
<Project Sdk="Microsoft.NET.Sdk">
	<PropertyGroup>
		<OutputType>Exe</OutputType>
		<TargetFramework>net8.0</TargetFramework>
		<LangVersion>9.0</LangVersion>
		<ImplicitUsings>disable</ImplicitUsings>
		<Nullable>enable</Nullable>
	</PropertyGroup>
</Project>
```

Uwaga techniczna: po ustawieniu `LangVersion` na `9.0` należało wyłączyć `ImplicitUsings`, ponieważ generowane `global using` wymagają C# 10.

3. Weryfikacja kompilacji aplikacji:

```powershell
dotnet build TermGUItmp.sln -c Release
```

Wynik:

```text
Kompiluj zakończono powodzeniem, z ostrzeżeniami w liczbie: 5 w 4,2s
```

Wniosek dla kroku 2a:

- Wymaganie implementacji aplikacji konsolowej w top-level statements zostało spełnione.
- Wymagana deklaracja `LangVersion` została dodana do projektu i poprawnie działa po dostosowaniu konfiguracji.

### 2b Nowy projekt + nowa solucja + referencja do EPPlus.dll (bez NuGet EPPlus)

Wykonane czynności:

1. Utworzono nowy projekt konsolowy i nową solucję poza biblioteką EPPlus (`EPPlus/src/EPPlus.sln` nie był modyfikowany):

```powershell
cd Krok2bConsole
dotnet new sln -n Krok2bConsole
dotnet new console -n Krok2bConsoleApp -f net8.0
dotnet sln Krok2bConsole.slnx add .\Krok2bConsoleApp\Krok2bConsoleApp.csproj
```

2. Dodano bezpośrednią referencję binarną do zbudowanej biblioteki EPPlus (bez instalacji EPPlus z NuGet):

Plik: `Krok2bConsole/Krok2bConsoleApp/Krok2bConsoleApp.csproj`

```xml
<ItemGroup>
	<Reference Include="EPPlus">
		<HintPath>..\..\EPPlus\src\EPPlus\bin\Release\net8.0\EPPlus.dll</HintPath>
		<Private>true</Private>
	</Reference>
</ItemGroup>
```

3. Dodano testowy kod używający EPPlus i zapisujący plik XLSX.

4. W trakcie uruchomienia wystąpił brakujący zestaw zależności runtime (`Microsoft.Extensions.Configuration.Abstractions`). Zgodnie z zaleceniem zadania dodano brakujące biblioteki przez NuGet:

```powershell
dotnet add package Microsoft.Extensions.Configuration.Json
dotnet add package Microsoft.IO.RecyclableMemoryStream
dotnet add package System.Security.Cryptography.Pkcs
dotnet add package System.ComponentModel.Annotations
dotnet add package System.Text.Encoding.CodePages
dotnet add package System.Security.Cryptography.Xml
```

5. Po uzupełnieniu zależności aplikacja uruchamia się poprawnie i generuje plik testowy:

```text
Utworzono plik: ...\Krok2bConsole\krok2b_epplus_test.xlsx
```

Wniosek dla kroku 2b:

- Utworzono oddzielny projekt konsolowy i oddzielną solucję, niezależną od `EPPlus/src/EPPlus.sln`.
- Referencja do biblioteki EPPlus została dodana jako referencja do lokalnego pliku DLL (bez NuGet EPPlus).
- Brakujące zależności zostały uzupełnione przez NuGet i aplikacja działa poprawnie.

![alt text](images/image-3.png)

### 2c (20%) Nowy dokument Excel, arkusz "Struktura katalogu", zawartość katalogu z ograniczeniem głębokości

Wykonane czynności:

1. W projekcie `Krok2bConsoleApp` zaimplementowano logikę tworzenia nowego pliku Excel i arkusza o nazwie `Struktura katalogu`.

2. Aplikacja przyjmuje dwa parametry wywołania:
- parametr 1: ścieżka katalogu do przeszukania,
- parametr 2: liczba określająca maksymalną głębokość przeszukiwania.

3. Zawartość katalogu (podkatalogi i pliki) jest wpisywana do kolejnych komórek jednej kolumny (kolumna A), z zachowaniem kolejności i wcięć dla poziomów zagnieżdżenia.

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2c_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2c_struktura_katalogu.xlsx
```

Wniosek dla kroku 2c:

- Spełniono wymaganie utworzenia nowego dokumentu Excel i arkusza `Struktura katalogu`.
- Zawartość katalogu jest wpisywana do kolejnych komórek jednej kolumny.
- Drugi parametr (głębokość) poprawnie ogranicza zakres przeszukiwania.
![alt text](images/image.png)
![alt text](images/image-2.png)

### 2d (15%) Dodatkowe informacje w kolejnych kolumnach: rozszerzenie, rozmiar, atrybuty

Wykonane czynności:

1. Rozszerzono raport w arkuszu `Struktura katalogu` o dodatkowe kolumny:
- kolumna A: element (katalog lub plik),
- kolumna B: rozszerzenie,
- kolumna C: rozmiar w bajtach,
- kolumna D: atrybuty systemowe.

2. Dla katalogów kolumny `Rozszerzenie` i `Rozmiar [B]` pozostają puste, natomiast w kolumnie `Atrybuty` zapisywane są ich atrybuty.

3. Dla plików zapisywane są:
- rozszerzenie z `FileInfo.Extension`,
- rozmiar z `FileInfo.Length`,
- atrybuty z `FileInfo.Attributes`.

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2d_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2d_struktura_katalogu.xlsx
```

Wniosek dla kroku 2d:

- Wymagane dodatkowe kolumny (rozszerzenie, rozmiar, atrybuty) zostały dodane i poprawnie wypełniane.
- Raport zachowuje wcześniejszą funkcję ograniczania głębokości przeszukiwania.
![alt text](images/image-1.png)

### 2e (15%) Zwijanie zawartości podkatalogów za pomocą konspektu danych (grupowanie)

Wykonane czynności:

1. Rozszerzono generator raportu w projekcie `Krok2bConsoleApp` o grupowanie wierszy odpowiadających zawartości każdego katalogu.

2. Dla każdego napotkanego podkatalogu zapamiętywany jest zakres wierszy jego elementów potomnych, a następnie tym wierszom ustawiany jest poziom konspektu (`OutlineLevel`) zależny od głębokości zagnieżdżenia.

3. Dzięki temu w arkuszu `Struktura katalogu` dostępne są standardowe kontrolki Excela do rozwijania i zwijania grup. Wersja 2e zapisuje wiersze potomne jako domyślnie zwinięte, więc po otwarciu pliku od razu widać różnicę względem raportu 2d.

4. Dodatkowo dla lepszej czytelności wiersze katalogów zostały wizualnie wyróżnione (pogrubienie i delikatne tło), co ułatwia odróżnienie katalogów od plików.

5. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2e_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2e_struktura_katalogu.xlsx
```

Wniosek dla kroku 2e:

- Spełniono wymaganie dodania konspektu danych (grupowania) dla zawartości podkatalogów.
- Wygenerowany arkusz umożliwia interaktywne zwijanie i rozwijanie gałęzi struktury katalogu bez utraty danych raportu.
![alt text](images/image-4.png)

### 2f (15%) Nowy arkusz `Statystyki` z listą 10 największych plików (malejąco)

Wykonane czynności:

1. Rozszerzono istniejący dokument raportu o drugi arkusz o nazwie `Statystyki`.

2. W arkuszu `Statystyki` dodano zestawienie plików znalezionych w analizowanym katalogu (z uwzględnieniem parametru głębokości), a następnie posortowano je malejąco po rozmiarze.

3. Do raportu wpisywanych jest maksymalnie 10 największych plików, wraz z kolumnami:
- `Lp.`,
- `Nazwa pliku`,
- `Ścieżka`,
- `Rozmiar [B]`.

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2f_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2f_struktura_katalogu.xlsx
```

Wniosek dla kroku 2f:

- Spełniono wymaganie dodania arkusza `Statystyki` do istniejącego dokumentu.
- Arkusz prezentuje listę 10 największych plików posortowaną malejąco według rozmiaru.

![alt text](images/image-5.png)

### 2g (15%) Dwa wykresy kołowe w arkuszu `Statystyki` dla zadanego rozszerzenia

Wykonane czynności:

1. Rozszerzono aplikację o opcjonalny trzeci parametr wywołania: `rozszerzenie` (np. `.cs`, `.md`, `.xlsx`).

2. W arkuszu `Statystyki` dodano tabelę pomocniczą porównującą dwie kategorie:
- pliki o zadanym rozszerzeniu,
- pozostałe pliki.

3. Na podstawie tej tabeli utworzono dwa wykresy kołowe:
- wykres udziału ilościowego (liczba plików),
- wykres udziału powierzchniowego (suma rozmiarów plików w bajtach).

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2g_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1 ".cs"
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2g_struktura_katalogu.xlsx
```

Wniosek dla kroku 2g:

- Spełniono wymaganie dodania dwóch wykresów kołowych w arkuszu `Statystyki` dla zadanego rozszerzenia.
- W przypadku braku widoczności wykresów w LibreOffice dokument można zweryfikować online w: https://onlinedocumentviewer.com/Viewer/

![alt text](images/image-6.png)

### 2h (15%) Dopracowanie wyglądu finalnego raportu

Wykonane czynności:

1. Dopracowano wizualnie oba arkusze (`Struktura katalogu`, `Statystyki`) tak, aby finalny dokument wyglądał zbliżony do wzorca.

2. W arkuszu `Struktura katalogu` dodano:
- tytuł sekcji,
- stylowane nagłówki tabeli,
- obramowania danych,
- filtrowanie nagłówków,
- zamrożenie nagłówka.

3. W arkuszu `Statystyki` dodano:
- tytuł i informacje o analizowanym rozszerzeniu,
- sekcje `TOP 10 największych plików` ze stylowanym nagłówkiem i obramowaniami,
- sekcje udziałów (ilościowych i powierzchniowych) z procentami,
- dwa wykresy kołowe rozmieszczone obok siebie pod tabelą danych.

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2h_struktura_katalogu.xlsx`

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1 ".cs"
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2h_struktura_katalogu.xlsx
```

Wniosek dla kroku 2h:

- Finalny dokument został dopracowany wizualnie i funkcjonalnie zgodnie z wymaganiem "powinien wyglądać mniej więcej tak".
- W przypadku różnic renderowania w LibreOffice podgląd można zweryfikować online: https://onlinedocumentviewer.com/Viewer/

![alt text](images/image-7.png)
![alt text](images/image-8.png)

### 2i (10%) Odporność na błędne ścieżki i brak dostępu

Wykonane czynności:

1. Rozszerzono walidację i obsługę błędów dla ścieżek wejściowych/wyjściowych:
- sprawdzenie istnienia katalogu wejściowego (`Directory.Exists`),
- osobna obsługa błędów zapisu raportu (`UnauthorizedAccessException`, `DirectoryNotFoundException`, `IOException`, `ArgumentException`, `NotSupportedException`).

2. Dodano bezpieczne przeszukiwanie katalogów i plików z osobną obsługą:
- `UnauthorizedAccessException` (brak dostępu),
- `DirectoryNotFoundException` (katalog nie istnieje),
- `FileNotFoundException` (plik nie istnieje),
- `IOException` (błąd wejścia/wyjścia).

3. Brak dostępu do wybranego podkatalogu lub pliku nie przerywa pracy programu:
- aplikacja wypisuje komunikat diagnostyczny,
- pomija niedostępny element,
- kontynuuje generowanie raportu dla pozostałych zasobów.

4. Wynik zapisywany jest do nowego pliku:

`Krok2bConsole/krok2i_struktura_katalogu.xlsx`

5. Wykonano dodatkowy test scenariusza braku dostępu na przygotowanym zbiorze:
- katalog testowy: `Krok2bConsole/StepI_TestData`,
- podkatalog `public` z dostępnymi plikami testowymi,
- podkatalog `private_denied` z celowo odebranym prawem odczytu dla bieżącego użytkownika.

Podczas uruchomienia aplikacja poprawnie wypisuje komunikaty typu `Brak dostępu do katalogu...` oraz `Brak dostępu do plików w katalogu...`, a następnie kontynuuje przetwarzanie i zapisuje raport.

Przykładowe uruchomienie:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole" 1 ".cs"
```

Przykładowe uruchomienie testu dostępu:

```powershell
dotnet run --project .\Krok2bConsole\Krok2bConsoleApp\Krok2bConsoleApp.csproj -c Release -- "d:\Inżynierka Informatyka\Programowanie w .NET\nowe\Lab2 - biblioteka EPPlus\Krok2bConsole\StepI_TestData" 3 ".cs"
```

Wynik uruchomienia:

```text
Utworzono plik: ...\Krok2bConsole\krok2i_struktura_katalogu.xlsx
```

Wniosek dla kroku 2i:

- Spełniono wymaganie oddzielnej obsługi błędnej ścieżki i braku dostępu bez użycia klasy `Exception`.
- Program jest odporny na niedostępne katalogi/plik i nie przerywa działania przy błędach uprawnień.
- Potwierdzono działanie na dedykowanym scenariuszu testowym z katalogiem celowo zablokowanym uprawnieniami.

![alt text](images/image-9.png)
![alt text](images/image-10.png)

