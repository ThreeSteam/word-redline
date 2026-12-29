using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Microsoft.Win32;

public class Observable : INotifyPropertyChanged {
    public event PropertyChangedEventHandler PropertyChanged;
    public void Changed(params string[] names) { foreach(string n in names) { var h=PropertyChanged; if(h!=null) h(this,new PropertyChangedEventArgs(n)); } }
}
public class FileItem {
    public string FullPath {get;set;}
    public string Name {get {return Path.GetFileName(FullPath);}}
    public string DirectoryName {get {return Path.GetDirectoryName(FullPath);}}
}
public class Choice {public int Index {get;set;} public string Label {get;set;} public string Path {get;set;} public override string ToString(){return Label;} }
public class Pair : Observable {
    public string NewPath {get;set;}
    public string NewName {get{return Path.GetFileName(NewPath);}}
    public string OldPath {get;set;}
    public string Output {get;set;}
    bool selected=true; int oldIndex=-1; string status="待配对",detail="",state="pending";
    public Action<Pair> OnChoice;
    public int Step {get;private set;}
    public Visibility Running {get{return Step>0?Visibility.Visible:Visibility.Collapsed;}}
    public Visibility Idle {get{return Step==0?Visibility.Visible:Visibility.Collapsed;}}
    public void Advance(int step){
        if(step<=Step)return;
        Step=step;
        status=step+" / 5   "+new[]{"","启动 Word","打开旧版","打开新版","比较文档","保存结果"}[step];
        Changed("Step","Status","Running","Idle");
    }
    public bool Selected {get{return selected;}set{selected=value;Changed("Selected");}}
    public int OldIndex {get{return oldIndex;}set{oldIndex=value;Changed("OldIndex");if(OnChoice!=null)OnChoice(this);}}
    public string Status {get{return status;}}
    public string Detail {get{return detail;}}
    public string BadgeBackground {get{return state=="success"?"#EAF6EF":state=="error"?"#FFF0EF":state=="pending"?"#FFF6E6":"#EEF3FB";}}
    public string BadgeForeground {get{return state=="success"?"#248452":state=="error"?"#CA534A":state=="pending"?"#A77828":"#53749D";}}
    public void SetStatus(string label,string kind,string description=null) {Step=0;Changed("Step","Running","Idle");status=label;state=kind;detail=description??label;Changed("Status","Detail","BadgeBackground","BadgeForeground","Output","OldPath");}
}
public static class OutputOptions {
    public static string Validate(string name) {
        if(string.IsNullOrWhiteSpace(name)) return "请输入子文件夹名称，例如 Legal。";
        if(name!=name.Trim() || name.EndsWith(".") || name=="." || name=="..") return "文件夹名称不能是点号，也不能以空格或句点结尾。";
        if(name.IndexOfAny(Path.GetInvalidFileNameChars())>=0 || name.Contains("/") || name.Contains("\\")) return "请输入单个文件夹名称，不要包含路径或 / \\ : 等字符。";
        if(Regex.IsMatch(name,@"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)",RegexOptions.IgnoreCase)) return "该名称是 Windows 保留名称，请换一个文件夹名称。";
        if(name.Length>255) return "文件夹名称过长。";
        return null;
    }
}
public class RedlineModel : Observable {
    public ObservableCollection<FileItem> OldFiles {get;private set;}
    public ObservableCollection<FileItem> NewFiles {get;private set;}
    public ObservableCollection<Choice> OldChoices {get;private set;}
    public ObservableCollection<Pair> Pairs {get;private set;}
    public Window Window; DataGrid grid; ListBox oldList,newList;
    readonly string folder=AppDomain.CurrentDomain.BaseDirectory;
    readonly string session=Path.Combine(Path.GetTempPath(),"WordRedline",Guid.NewGuid().ToString("N"));
    readonly JavaScriptSerializer json=new JavaScriptSerializer();
    readonly DispatcherTimer timer=new DispatcherTimer();
    readonly Queue<Pair> queue=new Queue<Pair>();
    sealed class Slot {
        public Process Worker;
        public Pair Row;
        public string Job, Owner;
        public DateTime Started;
    }
    readonly List<Slot> slots=new List<Slot>();
    readonly Queue<Pair> retries=new Queue<Pair>();
    bool busy,subfolder,retrying;
    int limit,peak,retried;
    public int ModeIndex {get;set;}
    string subfolderName="Legal",message="准备好文档后，就可以开始了。",summary="支持多文件批量配对";
    int total,finished,failed,unchanged; bool batchSubfolder; string batchFolder; string testDirectory;
    public bool CanEdit {get{return !busy;}}
    public bool CanNameFolder {get{return !busy && subfolder;}}
    public bool CanOpen {get{return grid!=null && grid.SelectedItem is Pair && File.Exists(((Pair)grid.SelectedItem).Output);}}
    public Visibility BusyVisibility {get{return busy?Visibility.Visible:Visibility.Collapsed;}}
    public Visibility ProgressVisibility {get{return busy?Visibility.Visible:Visibility.Collapsed;}}
    public double Progress {get{return total==0?0:100.0*(finished+(busy?slots.Sum(x=>x.Row==null?0:x.Row.Step/6.0):0))/total;}}
    public string Message {get{return message;}set{message=value;Changed("Message");}}
    public string PairSummary {get{return summary;}}
    public bool UseSubfolder {get{return subfolder;}set{subfolder=value;Changed("UseSubfolder","CanNameFolder","SaveHint","SaveHintColor");}}
    public string SubfolderName {get{return subfolderName;}set{subfolderName=value;Changed("SubfolderName","SaveHint","SaveHintColor");}}
    public string SaveHintColor {get{return subfolder && OutputOptions.Validate(subfolderName)!=null?"#C4483C":"#8090A5";}}
    public string SaveHint {get{
        string error=subfolder?OutputOptions.Validate(subfolderName):null;
        if(error!=null)return error;
        return (subfolder?"结果位置：新版所在文件夹 / "+subfolderName+"。":"结果保存在各新版文件旁。")+"有修订生成 Redline；无差别生成 TXT 记录；重名自动编号。";
    }}
    public RedlineModel() {OldFiles=new ObservableCollection<FileItem>();NewFiles=new ObservableCollection<FileItem>();OldChoices=new ObservableCollection<Choice>();Pairs=new ObservableCollection<Pair>();timer.Interval=TimeSpan.FromMilliseconds(180);timer.Tick+=(s,e)=>Poll();}
    T Find<T>(string name) where T:FrameworkElement {return (T)Window.FindName(name);}
    public void Wire(Window window) {
        Window=window;Window.DataContext=this;grid=Find<DataGrid>("PairsGrid");oldList=Find<ListBox>("OldList");newList=Find<ListBox>("NewList");
        foreach(string side in new[]{"Old","New"}) {
            bool isOld=side=="Old";
            Find<Button>("Add"+side).Click+=(s,e)=>Choose(isOld);
            Find<Button>("Remove"+side).Click+=(s,e)=>Remove(isOld);
            Border drop=Find<Border>(side+"Drop");
            drop.PreviewDragOver+=(s,e)=> {e.Effects=CanEdit && e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;drop.BorderBrush=new SolidColorBrush(Color.FromRgb(37,99,235));};
            drop.DragLeave+=(s,e)=>drop.BorderBrush=new SolidColorBrush(Color.FromRgb(226,231,239));
            drop.PreviewDrop+=(s,e)=> {drop.BorderBrush=new SolidColorBrush(Color.FromRgb(226,231,239));if(CanEdit && e.Data.GetDataPresent(DataFormats.FileDrop))AddFiles((string[])e.Data.GetData(DataFormats.FileDrop),isOld);e.Handled=true;};
        }
        oldList.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete && CanEdit){Remove(true);e.Handled=true;}};
        newList.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete && CanEdit){Remove(false);e.Handled=true;}};
        Find<RadioButton>("Stable").Checked+=(s,e)=>ModeIndex=0;
        Find<RadioButton>("Fast").Checked+=(s,e)=>ModeIndex=1;
        Find<RadioButton>("Turbo").Checked+=(s,e)=>ModeIndex=2;
        Find<Button>("Start").Click+=(s,e)=>Begin();Find<Button>("Cancel").Click+=(s,e)=>Cancel();
        Find<Button>("Clear").Click+=(s,e)=>{OldFiles.Clear();NewFiles.Clear();Refresh();};
        Find<Button>("OpenOutput").Click+=(s,e)=>OpenOutput();grid.SelectionChanged+=(s,e)=>Changed("CanOpen");
        grid.MouseDoubleClick+=(s,e)=>{if(CanOpen)OpenOutput();};
        Window.Closing+=(s,e)=>{if(busy)Cancel();};
        using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("logo.png")) {
            var logo=new BitmapImage();logo.BeginInit();logo.CacheOption=BitmapCacheOption.OnLoad;logo.StreamSource=stream;logo.EndInit();logo.Freeze();Find<Image>("BrandIcon").Source=logo;
        }
        using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("app.ico")) {Window.Icon=BitmapFrame.Create(stream,BitmapCreateOptions.None,BitmapCacheOption.OnLoad);}
    }
    void Choose(bool isOld) {var d=new OpenFileDialog {Multiselect=true,Filter="Word 文档|*.docx;*.doc;*.docm"};if(d.ShowDialog(Window)==true)AddFiles(d.FileNames,isOld);}
    void Remove(bool isOld) {var list=isOld?oldList:newList;var files=isOld?OldFiles:NewFiles;foreach(var item in list.SelectedItems.Cast<FileItem>().ToArray())files.Remove(item);Refresh();}
    public void AddFiles(IEnumerable<string> paths,bool isOld) {
        if(busy)return;int ignored=0;var files=isOld?OldFiles:NewFiles;
        foreach(string path in paths) {
            if(!File.Exists(path)||!new[]{".docx",".doc",".docm"}.Contains(Path.GetExtension(path).ToLowerInvariant())||Path.GetFileName(path).StartsWith("~$")){ignored++;continue;}
            string full=Path.GetFullPath(path);if(!files.Any(f=>string.Equals(f.FullPath,full,StringComparison.OrdinalIgnoreCase)))files.Add(new FileItem {FullPath=full});
        }
        Refresh();if(ignored>0)Alert("部分文件无法添加","已跳过 "+ignored+" 个文件，请检查文件是否存在，并选择 DOC、DOCX 或 DOCM 文档。");
    }
    void Refresh() {
        Pairs.Clear();OldChoices.Clear();OldChoices.Add(new Choice {Index=-1,Label="请选择对应旧版"});
        for(int i=0;i<OldFiles.Count;i++)OldChoices.Add(new Choice {Index=i,Label=(i+1)+" · "+OldFiles[i].Name,Path=OldFiles[i].FullPath});
        int[] matches=MatchFiles.Suggest(OldFiles.Select(f=>f.FullPath).ToArray(),NewFiles.Select(f=>f.FullPath).ToArray());
        for(int i=0;i<NewFiles.Count;i++) {
            var p=new Pair {NewPath=NewFiles[i].FullPath,OldIndex=matches[i],OldPath=matches[i]<0?null:OldFiles[matches[i]].FullPath};
            p.SetStatus(matches[i]<0?"待手动配对":"已建议配对",matches[i]<0?"pending":"ready");
            p.OnChoice=row=>{row.Output=null;Changed("CanOpen");row.OldPath=row.OldIndex<0?null:OldFiles[row.OldIndex].FullPath;row.SetStatus(row.OldIndex<0?"待手动配对":"已调整配对",row.OldIndex<0?"pending":"ready");UpdateSummary();};Pairs.Add(p);
        }
        UpdateSummary();Message="确认新旧对应关系后，点击开始比对。";Changed("CanOpen");
    }
    void UpdateSummary(){summary=Pairs.Count==0?"支持多文件批量配对":Pairs.Count+" 组文档  ·  "+Pairs.Count(p=>p.OldIndex>=0)+" 组已配对";Changed("PairSummary");}
    void SetBusy(bool value){busy=value;Changed("CanEdit","CanNameFolder","BusyVisibility","ProgressVisibility","Progress");}
    readonly List<string> errors=new List<string>();
    Window Notice(string title,string text,bool success){
        var dialog=new Window {Owner=Window,WindowStartupLocation=WindowStartupLocation.CenterOwner,
            Title=title,Width=480,SizeToContent=SizeToContent.Height,ResizeMode=ResizeMode.NoResize,
            WindowStyle=WindowStyle.None,AllowsTransparency=true,ShowInTaskbar=false,
            Background=Brushes.Transparent,FontFamily=Window.FontFamily,Foreground=Window.Foreground,Icon=Window.Icon};
        var panel=new StackPanel {Margin=new Thickness(26,24,26,22)};
        var header=new StackPanel {Orientation=Orientation.Horizontal};
        var accent=success?(Brush)Window.FindResource("Accent"):new SolidColorBrush(Color.FromRgb(196,72,60));
        header.Children.Add(new Border {Width=38,Height=38,CornerRadius=new CornerRadius(19),
            Background=new SolidColorBrush(success?Color.FromRgb(232,241,255):Color.FromRgb(255,239,236)),
            Child=new TextBlock {FontFamily=new FontFamily("Segoe MDL2 Assets"),Text=success?"\uE73E":"\uE7BA",
                FontSize=19,Foreground=accent,HorizontalAlignment=HorizontalAlignment.Center,VerticalAlignment=VerticalAlignment.Center}});
        header.Children.Add(new TextBlock {Text=title,FontSize=20,FontWeight=FontWeights.SemiBold,
            VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(14,0,0,0)});
        panel.Children.Add(header);
        panel.Children.Add(new ScrollViewer {MaxHeight=240,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=new Thickness(0,18,0,22),
            Content=new TextBlock {Text=text,Foreground=new SolidColorBrush(Color.FromRgb(76,95,124)),TextWrapping=TextWrapping.Wrap,FontSize=14,LineHeight=23}});
        var ok=new Button {Content=success?"完成":"知道了",IsDefault=true,IsCancel=true,Width=102,HorizontalAlignment=HorizontalAlignment.Right,Style=(Style)Window.FindResource("Primary")};
        ok.Click+=(s,e)=>dialog.Close();
        panel.Children.Add(ok);
        dialog.Content=new Border {Style=(Style)Window.FindResource("Card"),Margin=new Thickness(18),Child=panel};
        return dialog;
    }
    void Alert(string title,string text){Notice(title,text,false).ShowDialog();}
    public Window PreviewNotice(){
        return Notice("批量比对完成","共 8 组，5 组存在修订，3 组无差别。\n结果已保存到各新版目录下的「Legal」。",true);
    }
    bool Block(string reason){
        Message=reason;
        if(testDirectory==null)Alert("无法开始比对",reason);
        return false;
    }
    public bool Begin() {
        if(busy)return false;grid.CommitEdit(DataGridEditingUnit.Cell,true);grid.CommitEdit(DataGridEditingUnit.Row,true);
        if(UseSubfolder){string error=OutputOptions.Validate(SubfolderName);if(error!=null){return Block(error);}}
        var selected=Pairs.Where(p=>p.Selected).ToArray();if(selected.Length==0){return Block("请添加文档，并至少选择一组进行比对。");}
        foreach(var p in selected) {
            if(p.OldIndex<0||p.OldIndex>=OldFiles.Count){return Block(p.NewName+" 尚未配对，请选择旧版，或取消勾选该行。");}

            if(string.Equals(OldFiles[p.OldIndex].FullPath,p.NewPath,StringComparison.OrdinalIgnoreCase)){return Block("新旧版不能是同一个文件。");}
            if(!File.Exists(OldFiles[p.OldIndex].FullPath)||!File.Exists(p.NewPath)){return Block(p.NewName+" 对应的文件已移动或删除，请重新添加。");}
        }
        try{Directory.CreateDirectory(session);}catch(Exception ex){return Block(ex.Message);}
        batchSubfolder=UseSubfolder;batchFolder=SubfolderName;total=selected.Length;finished=failed=unchanged=0;queue.Clear();
        foreach(var p in selected){p.Output=null;p.SetStatus("等待比对","ready");queue.Enqueue(p);}
        errors.Clear();retries.Clear();retrying=false;peak=retried=0;
        limit=Math.Min(total,ModeIndex==2?7:ModeIndex==1?3:1);
        SetBusy(true);Changed("CanOpen");Dispatch();if(busy)timer.Start();return true;
    }
    void Dispatch(){
        // Drain all independent instances before retrying failed pairs serially.
        while(true){
            while(queue.Count>0 && slots.Count<limit){
                var slot=new Slot();slots.Add(slot);StartJob(slot);
            }
            if(slots.Count>0)break;
            if(retries.Count==0){Finish();return;}
            limit=1;retrying=true;retried=retries.Count;
            while(retries.Count>0)queue.Enqueue(retries.Dequeue());
        }
        peak=Math.Max(peak,slots.Count);
        var running=slots.Where(x=>x.Row!=null).ToArray();
        string prefix=retrying?"稳定模式重试": "正在比对";
        Message=running.Length==0?"正在关闭 Word 实例…":
            limit==1?prefix+" "+(finished+1)+" / "+total+"  ·  "+running[0].Row.NewName+"  ·  "+(int)(DateTime.Now-running[0].Started).TotalSeconds+" 秒":
            "已完成 "+finished+" / "+total+"  ·  "+running.Length+" 组比对中"+(retries.Count>0?"  ·  "+retries.Count+" 组待重试":"");
        Changed("Progress");
    }
    void StartJob(Slot slot){
        string previous=slot.Job;
        var row=slot.Row=queue.Dequeue();
        string job=slot.Job=Path.Combine(session,Guid.NewGuid().ToString("N")+".json");
        try{
            File.WriteAllText(job,json.Serialize(new {Old=OldFiles[row.OldIndex].FullPath,New=row.NewPath,More=queue.Count>0,UseSubfolder=batchSubfolder,SubfolderName=batchFolder}),new UTF8Encoding(true));
            if(slot.Worker!=null){
                Signal(previous,job);
            }else{
                slot.Owner=job;
                var info=new ProcessStartInfo(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),@"WindowsPowerShell\v1.0\powershell.exe"),"-NoProfile -STA -ExecutionPolicy Bypass -File \""+Path.Combine(folder,"CompareWorker.ps1")+"\" -JobFile \""+job+"\"");
                info.UseShellExecute=false;info.CreateNoWindow=true;info.WorkingDirectory=folder;slot.Worker=Process.Start(info);
            }
            slot.Started=DateTime.Now;row.Advance(1);if(limit==1)grid.ScrollIntoView(row);
        }catch(Exception ex){Fail(slot,"启动失败："+ex.Message);}
    }
    static void Signal(string previous,string next){
        File.WriteAllText(previous+".tmp",next);
        File.Move(previous+".tmp",previous+".next");
    }
    Dictionary<string,object> Read(string file){return json.Deserialize<Dictionary<string,object>>(File.ReadAllText(file,Encoding.UTF8));}
    void Poll(){
        if(!busy)return;
        foreach(var slot in slots.ToArray()){
            try{Check(slot);}catch(Exception ex){Fail(slot,ex.Message);}
        }
        Dispatch();
    }
    void Check(Slot slot){
        string job=slot.Job;
        var row=slot.Row;
        bool exited=slot.Worker.HasExited;
        if(row==null){
            if(exited)Release(slot,false);
            else if((DateTime.Now-slot.Started).TotalSeconds>30)Release(slot,true);
            return;
        }
        if(!exited&&!File.Exists(job+".ready")){
            string phase="启动比对进程";DateTime at=slot.Started;
            try{var p=Read(job+".phase");phase=(string)p["Phase"];at=DateTime.Parse((string)p["At"]);}catch{}
            row.Advance(phase=="打开旧版文档"?2:phase=="打开新版文档"?3:phase=="比较文档"?4:phase.StartsWith("保存")?5:1);
            if((DateTime.Now-at).TotalSeconds<=(phase=="比较文档"?600:90))return;
            if(!File.Exists(job+".result")){Fail(slot,"超时："+phase);return;}
            StopOwned(slot);exited=true;
        }
        var r=Read(job+".result");
        if(!Convert.ToBoolean(r["Success"])){Fail(slot,Convert.ToString(r["Error"]));return;}
        row.Output=(string)r["Output"];
        bool same=Convert.ToBoolean(r["NoDifference"]);
        row.SetStatus(same?"无差别":"存在修订","success",row.Output);
        if(same)unchanged++;
        finished++;slot.Row=null;Changed("CanOpen");
        if(exited)Release(slot,false);
        else if(queue.Count>0)StartJob(slot);
        else {slot.Started=DateTime.Now;Signal(job,"");}
    }
    void Fail(Slot slot,string error){
        var row=slot.Row;
        Release(slot,true);
        if(row==null)return;
        if(limit>1){
            retries.Enqueue(row);row.SetStatus("待串行重试","pending",error);
        }else{
            row.SetStatus("比对失败","error",error);
            errors.Add(row.NewName+" — "+error);failed++;finished++;
        }
    }
    void StopOwned(Slot slot){
        try{if(slot.Worker!=null&&!slot.Worker.HasExited){slot.Worker.Kill();slot.Worker.WaitForExit(2000);}}catch{}
        try{var o=Read(slot.Owner+".owner");using(var p=Process.GetProcessById(Convert.ToInt32(o["Id"])))if(p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase)&&p.StartTime.Ticks==Convert.ToInt64(o["Ticks"]))p.Kill();}catch{}
    }
    void Release(Slot slot,bool stop){
        if(stop)StopOwned(slot);
        if(slot.Worker!=null)slot.Worker.Dispose();
        slots.Remove(slot);
    }
    void Cancel(){
        timer.Stop();
        foreach(var slot in slots.ToArray()){
            Release(slot,true);
            if(slot.Row!=null)slot.Row.SetStatus("已停止","pending");
        }
        foreach(var p in queue.Concat(retries))p.SetStatus("未执行","pending");
        queue.Clear();retries.Clear();SetBusy(false);Message="已停止。已生成的结果仍保留在输出文件夹。";
    }
    void Finish(){
        timer.Stop();SetBusy(false);Message="已完成："+(finished-failed-unchanged)+" 组存在修订，"+unchanged+" 组无差别"+(failed>0?"，"+failed+" 组失败（悬停状态查看原因）":"")+(failed==finished?"。":"。结果已保存"+(batchSubfolder?"到各新版目录下的「"+batchFolder+"」。":"在各新版文件旁。"));
        if(retried>0)Message+=" 已用稳定模式重试 "+retried+" 组。";
        var first=Pairs.FirstOrDefault(p=>p.Selected&&File.Exists(p.Output));if(first!=null)grid.SelectedItem=first;Changed("CanOpen");
        if(testDirectory!=null){File.WriteAllText(Path.Combine(testDirectory,"batch-result.json"),json.Serialize(new {Total=total,Peak=peak,Retried=retried,Failed=failed,Unchanged=unchanged,Message=Message,Statuses=Pairs.Select(p=>p.Status).ToArray(),Outputs=Pairs.Select(p=>p.Output).ToArray()}));Program.ExitCode=failed==0?0:1;Window.Close();}
        else if(total==1&&unchanged==1)Notice("新旧文件无差别","已生成比对记录。\n"+Pairs.First(p=>p.Selected).Output,true).ShowDialog();
        else if(failed>0)Alert("比对失败",Message+"\n\n"+string.Join("\n",errors.Take(5))+(failed>5?"\n其余错误请查看各行状态。":""));
        else Notice(total>1?"批量比对完成":"比对完成",Message,true).ShowDialog();
    }
    void OpenOutput(){var p=grid.SelectedItem as Pair;if(p==null||!File.Exists(p.Output))return;try{Process.Start(new ProcessStartInfo(p.Output){UseShellExecute=true});}catch(Exception ex){Alert("无法打开结果",ex.Message);}}
    public void Demo(){
        OldFiles.Add(new FileItem {FullPath=@"C:\项目资料\A轮\投资协议_定稿.docx"});OldFiles.Add(new FileItem {FullPath=@"C:\项目资料\A轮\股东协议_定稿.docx"});OldFiles.Add(new FileItem {FullPath=@"C:\项目资料\A轮\公司章程.docx"});
        NewFiles.Add(new FileItem {FullPath=@"C:\项目资料\B轮\投资协议_0920.docx"});NewFiles.Add(new FileItem {FullPath=@"C:\项目资料\B轮\股东协议_修订版.docx"});NewFiles.Add(new FileItem {FullPath=@"C:\项目资料\B轮\公司章程_新版.docx"});Refresh();UseSubfolder=true;Pairs[0].SetStatus("存在修订","success");Pairs[1].Advance(4);total=3;finished=1;slots.Add(new Slot{Row=Pairs[1]});SetBusy(true);Message="正在比对 2 / 3  ·  "+Pairs[1].NewName;Pairs[2].SetStatus("等待比对","pending");
    }
    public void BatchTest(string directory,string mode){
        testDirectory=directory;
        AddFiles(Directory.GetFiles(Path.Combine(directory,"old"),"*.docx"),true);AddFiles(Directory.GetFiles(Path.Combine(directory,"new"),"*.docx"),false);
        if(busy||slots.Count!=0)throw new Exception("Unexpected automatic start");
        File.WriteAllText(Path.Combine(directory,"manual-start-pass.txt"),"PASS");
        int selected=Pairs[0].OldIndex;Pairs[0].OldIndex=-1;if(Begin())throw new Exception("Unpaired row accepted");Pairs[0].OldIndex=selected;
        UseSubfolder=mode!="off";SubfolderName=mode=="default"||mode=="off"?"Legal":mode;
        if(!Begin())throw new Exception(Message);
    }
}
public static class Program {
    public static int ExitCode;
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr window,int attr,ref int value,int size);
    [STAThread] public static int Main(string[] args){
        try{
            if(args.Length>0&&args[0]=="/selftest"){SelfTest();return 0;}
            var app=new Application();Window window;
            using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream("MainWindow.xaml"))window=(Window)XamlReader.Load(s);
            var model=new RedlineModel();model.Wire(window);
            window.SourceInitialized+=(s,e)=>{try{int rounded=2;DwmSetWindowAttribute(new WindowInteropHelper(window).Handle,33,ref rounded,4);}catch{}};
            window.ContentRendered+=(s,e)=>{
                try{
                    if(args.Length>0&&args[0]=="/dialogpreview"){
                        var preview=model.PreviewNotice();preview.ContentRendered+=(a,b)=>{Screenshot(preview,args[1]);preview.Close();};preview.ShowDialog();window.Close();return;
                    }
                    if(args.Length>0&&args[0]=="/batchtest"){((RadioButton)window.FindName(args.Length>3&&args[3]=="7"?"Turbo":args.Length>3&&args[3]=="3"?"Fast":"Stable")).IsChecked=true;model.BatchTest(args[1],args.Length>2?args[2]:"off");return;}
                    if(args.Length>0&&(args[0]=="/smoketest"||args[0]=="/preview")){
                        if(args[0]=="/preview")model.Demo();
                        var timer=new DispatcherTimer {Interval=TimeSpan.FromMilliseconds(900)};
                        timer.Tick+=(a,b)=>{timer.Stop();try{if(args.Length>1)Screenshot(window,args[1]);}catch(Exception ex){File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"test-error.txt"),ex.ToString());ExitCode=1;}window.Close();};timer.Start();
                    }
                }catch(Exception ex){ExitCode=1;File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"test-error.txt"),ex.ToString());window.Close();}
            };
            app.Run(window);return ExitCode;
        }catch(Exception ex){if(args.Length>0){File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"test-error.txt"),ex.ToString());}else MessageBox.Show(ex.ToString(),"Word Redline 启动失败");return 1;}
    }
    static void Screenshot(Window window,string file){window.UpdateLayout();var content=(FrameworkElement)window.Content;var bmp=new RenderTargetBitmap((int)content.ActualWidth,(int)content.ActualHeight,96,96,PixelFormats.Pbgra32);var visual=new DrawingVisual();using(var dc=visual.RenderOpen()){dc.DrawRectangle(window.Background,null,new Rect(0,0,content.ActualWidth,content.ActualHeight));dc.DrawRectangle(new VisualBrush(content),null,new Rect(0,0,content.ActualWidth,content.ActualHeight));}bmp.Render(visual);var encoder=new PngBitmapEncoder();encoder.Frames.Add(BitmapFrame.Create(bmp));using(var stream=File.Create(file))encoder.Save(stream);}
    static void Assert(bool ok,string why){if(!ok)throw new Exception(why);}
    static void SelfTest(){
        Assert(MatchFiles.Suggest(new[]{"old/远山股东协议.docx","old/云帆股东协议.docx","old/远山保密协议.docx","old/远山公司章程.docx"},new[]{"new/云帆_SHA_final.docx","new/远山_NDA_v3.docx","new/AOA_远山.docx","new/SHA_远山.docx"}).SequenceEqual(new[]{1,2,3,0}),"keyword case 0");
        Assert(MatchFiles.Suggest(new[]{"old/1号基金合伙协议.docx","old/2号基金合伙协议.docx"},new[]{"new/2号基金_LPA_20261201.docx","new/１号基金_合伙协议_修订版.docx"}).SequenceEqual(new[]{1,0}),"keyword case 1");
        Assert(MatchFiles.Suggest(new[]{"old/董事会决议.docx","old/股东会决议.docx","old/公司章程.docx","old/章程修正案.docx"},new[]{"new/20261201 花城股东决定.docx","new/花城董事决定.docx","new/花城章程修订案.docx","new/花城章程.docx"}).SequenceEqual(new[]{1,0,3,2}),"keyword case 2");
        Assert(MatchFiles.Suggest(new[]{"old/交割清单.docx","old/付款通知书.docx"},new[]{"new/云帆新能源A轮融资项目-付款通知书-内部反馈.docx","new/华南某项目第3轮交割清单.docx"}).SequenceEqual(new[]{1,0}),"keyword case 3");
        Assert(MatchFiles.Suggest(new[]{"old/华北投资协议.docx","old/华南投资协议.docx"},new[]{"new/投资协议最终版.docx","new/西部投资协议.docx","new/华南增资协议.docx"}).SequenceEqual(new[]{-1,-1,1}),"keyword case 4");
        Assert(MatchFiles.Suggest(new[]{"old/甲股份转让协议.docx","old/乙保密合同.docx"},new[]{"new/甲SPA.docx","new/乙NDA.docx","new/甲股份转让协议（受让方）.docx"}).SequenceEqual(new[]{0,1,0}),"keyword case 5");
        Assert(MatchFiles.Suggest(new[]{"股份转让协议.docx"},new[]{"甲.docx","乙.docx","股份转让协议.docx"}).SequenceEqual(new[]{0,0,-1}),"one to many");
        Assert(MatchFiles.Suggest(new[]{"股份转让协议.docx","章程.docx"},new[]{"股份转让协议甲.docx","股份转让协议乙.docx","新版章程.docx"}).SequenceEqual(new[]{0,0,1}),"reuse with multiple originals");
        Assert(MatchFiles.Suggest(new[]{"甲投资协议.docx","甲股东协议.docx","甲章程.docx"},new[]{"乙章程新版.docx","乙增资协议.docx","乙股东协议.docx"}).SequenceEqual(new[]{2,0,1}),"keyword pairing");
        Assert(MatchFiles.Suggest(new[]{"甲投资协议.docx","乙投资协议.docx"},new[]{"丙投资协议.docx"})[0]<0,"ambiguous pairing");
        Assert(MatchFiles.Suggest(new[]{"same.docx"},new[]{"same.docx"})[0]<0,"identical file");
        foreach(var name in new[]{"Legal","法务输出","Legal Review"})Assert(OutputOptions.Validate(name)==null,"Valid folder "+name);
        foreach(var name in new[]{""," ",".","..","../outside","C:\\outside","Legal/test","Legal\\test","CON","con.docx","LPT1","Legal.","Legal ","bad:name"})Assert(OutputOptions.Validate(name)!=null,"Invalid folder "+name);
        var m=new RedlineModel();Assert(!m.UseSubfolder&&m.SubfolderName=="Legal","default options");
        File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"selftest-result.txt"),"PASS: matching, 17 folder-name cases and default output options");
    }
}
