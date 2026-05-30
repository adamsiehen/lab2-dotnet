using System;
using System.IO;
using TermGUItmp;
using Terminal.Gui;

var savePath = new Label("Ścieżka zapisu: ") { X = 3, Y = 2 };
var path = new Label("Ścieżka do przeszukania: ")
{
    X = Pos.Left(savePath),
    Y = Pos.Top(savePath) + 2
};
var depth = new Label("Głębokość przeszukiwania: ")
{
    X = Pos.Left(path),
    Y = Pos.Top(path) + 2
};
var savePathText = new TextField("")
{
    X = Pos.Right(depth),
    Y = Pos.Top(savePath),
    Width = 40
};
var pathText = new TextField("")
{
    X = Pos.Left(savePathText),
    Y = Pos.Top(path),
    Width = 40
};
var depthText = new TextField("")
{
    X = Pos.Left(savePathText),
    Y = Pos.Top(depth),
    Width = Dim.Width(pathText)
};

var textBox = new Label("")
{
    X = Pos.Left(path),
    Y = Pos.Top(depthText) + 2,
};


var submit = new Button(50, 10, "Submit");

submit.Clicked += () => { StartExecution(); };

void StartExecution()
{

    if (savePathText.Text.IsEmpty || pathText.Text.IsEmpty || depthText.Text.IsEmpty)
    {
        textBox.Text = "Nie podano wszystkich parametrów";
        return;
    }

    string[] parts = savePathText.Text.ToString().Split(".");


    if (!parts[parts.Length - 1].Equals("xlsx"))
    {
        savePathText.Text += ".xlsx";
    }

    FileInfo saveFile = new FileInfo(savePathText.Text.ToString());
    if (saveFile.Exists)
    {
        textBox.Text = "Plik o takiej nazwie już istnieje!";
        return;
    }

    DirectoryInfo directory = new DirectoryInfo(pathText.Text.ToString());
    if (!directory.Exists)
    {
        textBox.Text = "Ten katalog nie istnieje!";
        return;
    }

    FileAttributes dirFileAttr = File.GetAttributes(pathText.Text.ToString());
    if (!((dirFileAttr & FileAttributes.Directory) == FileAttributes.Directory))
    {
        textBox.Text = "To plik, a nie katalog!";
        return;
    }

    bool doNotExecute = false;
    int maxDepth;
    if (!Int32.TryParse(depthText.Text.ToString(), out maxDepth))
    {
        textBox.Text = "Podana glebokosc nie jest liczbą!";
        return;
    }
    RaportGenerator rg = new RaportGenerator();

    if (rg.GenerateRaport(directory, maxDepth, saveFile))
        textBox.Text += "Pomyślnie utworzono plik!\n" +
            "Znajduje się on w pliku : " + savePathText.Text.ToString();
    else
        textBox.Text += "Odmowa dostępu do pliku : " + savePathText.Text.ToString();
}

var win = new Window("Nazwa programu - naciśnij Ctrl+Q, aby zamknąć")
{
    X = 0,
    Y = 1, // Leave one row for the toplevel menu

    // By using Dim.Fill(), it will automatically resize without manual intervention
    Width = Dim.Fill(),
    Height = Dim.Fill()
};

win.Add(
    // The ones with my favorite layout system, Computed
    savePath, path, depth, savePathText, pathText, depthText,

    // The ones laid out like an australopithecus, with Absolute positions:
    submit,
    textBox
);

Application.Init();
var top = Application.Top;
top.Add(win);
Application.Run();
Application.Shutdown();