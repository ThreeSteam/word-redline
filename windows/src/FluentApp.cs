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
    public bool Manual {get;set;}
    public string State {get{return state;}}
    bool selected=true; int oldIndex=-1; string status="待配对",detail="",state="pending";
    public Action<Pair> OnChoice;
    public int Step {get;private set;}
    public Visibility Running {get{return Step>0?Visibility.Visible:Visibility.Collapsed;}}
    public Visibility Idle {get{return Step==0?Visibility.Visible:Visibility.Collapsed;}}
    public void Advance(int step){
        if(step<=Step)return;
        Step=step;
        status=new[]{"","启动 Word","打开旧版","打开新版","正在比较","保存结果"}[step];
        Changed("Step","Part","Status","Running","Idle","Detail");
    }
    public double Part {get{return Step/5.0;}}
    public Visibility Finished {get{return state=="success"?Visibility.Visible:Visibility.Collapsed;}}
    public bool Selected {get{return selected;}set{selected=value;Changed("Selected");}}
    public int OldIndex {get{return oldIndex;}set{oldIndex=value;Changed("OldIndex");if(OnChoice!=null)OnChoice(this);}}
    public string Status {get{return status;}}
    public string Detail {get{return detail;}}
    public string BadgeForeground {get{return Look.Color(state=="success"?(status=="无差别"?"#1F8A4C":"AccentText"):state=="error"?"#D70015":state=="pending"&&OldIndex<0?"#A05A00":"#6E6E73");}}
    public void SetStatus(string label,string kind,string description=null) {Step=0;Changed("Step","Part","Running","Idle");status=label;state=kind;detail=description??label;Changed("Status","Detail","Finished","BadgeForeground","Output","OldPath");}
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
// Ties a worker and the Word instance it starts together, so both end even if this program is killed.
sealed class ProcessJob {
    [StructLayout(LayoutKind.Sequential)] struct Limits {
        public long ProcessTime,JobTime; public uint Flags; public UIntPtr MinSet,MaxSet; public uint Active; public UIntPtr Affinity; public uint Priority,Scheduling;
        public ulong Io1,Io2,Io3,Io4,Io5,Io6; public UIntPtr ProcessMemory,JobMemory,PeakProcess,PeakJob;
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern IntPtr CreateJobObject(IntPtr security,string name);
    [DllImport("kernel32.dll")] static extern bool SetInformationJobObject(IntPtr job,int kind,ref Limits limits,int size);
    [DllImport("kernel32.dll")] static extern bool AssignProcessToJobObject(IntPtr job,IntPtr process);
    [DllImport("kernel32.dll")] static extern bool TerminateJobObject(IntPtr job,uint code);
    // The handle stays open until the program exits: closing it earlier could cut off Word while it is quitting.
    readonly IntPtr handle=CreateJobObject(IntPtr.Zero,null);
    public ProcessJob(Process process) {
        var limits=new Limits {Flags=0x2000};
        SetInformationJobObject(handle,9,ref limits,Marshal.SizeOf(typeof(Limits)));
        AssignProcessToJobObject(handle,process.Handle);
    }
    public void Kill() {TerminateJobObject(handle,1);}
}
static class TempFiles {
    // The worker records its temporary output so a forced stop can remove it.
    public static void DeleteOutput(string job) {
        try {
            string file=File.ReadAllText(job+".temp").Trim();
            if(!Regex.IsMatch(Path.GetFileName(file),@"^~(rl|ps)-[0-9a-f]{8}\.(docx|txt|pdf)$"))return;
            for(int i=0;i<20&&File.Exists(file);i++){try{File.Delete(file);}catch{System.Threading.Thread.Sleep(50);}}
        } catch {}
    }
    public static void DeleteSession(string session) {
        // A worker that was just stopped can hold its working folder for a moment.
        for(int i=0;i<20&&Directory.Exists(session);i++){try{Directory.Delete(session,true);}catch{System.Threading.Thread.Sleep(50);}}
    }
    // Sessions left behind by a crash hold document paths. Every batch writes new files, so an active one is never this old.
    public static void DeleteOldSessions(string root) {
        System.Threading.ThreadPool.QueueUserWorkItem(state=>{
            try {
                foreach(string dir in Directory.GetDirectories(root))
                    if(Regex.IsMatch(Path.GetFileName(dir),"^[0-9a-f]{32}$")&&Directory.GetLastWriteTimeUtc(dir)<DateTime.UtcNow.AddDays(-7))DeleteSession(dir);
            } catch {}
        });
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
        public ProcessJob Group;
        public Pair Row;
        public string Job, Owner;
        public DateTime Started, PhaseAt;
        public string Phase;
    }
    readonly List<Slot> slots=new List<Slot>();
    readonly Queue<Pair> retries=new Queue<Pair>();
    bool busy,subfolder,retrying;
    int limit,peak,retried;
    // Measured with contract-length documents: 2 to 4 instances take the same time, 1 and 5 or more are slower. Two need the least memory.
    public int Parallel=2;
    string subfolderName="Legal",message="",summary="";
    int total,finished,failed,unchanged,commentOnly; bool batchSubfolder; string batchFolder; string testDirectory;
    public bool CanEdit {get{return !busy;}}
    public bool CanStart {get{return !busy && Pairs.Count>0;}}
    public Visibility HasFiles {get{return OldFiles.Count+NewFiles.Count>0?Visibility.Visible:Visibility.Collapsed;}}
    public Visibility ReadyVisibility {get{return busy?Visibility.Collapsed:Visibility.Visible;}}
    public string SaveError {get{return subfolder?OutputOptions.Validate(subfolderName):null;}}
    public bool CanNameFolder {get{return !busy && subfolder;}}
    public bool CanOpen {get{return grid!=null && grid.SelectedItem is Pair && File.Exists(((Pair)grid.SelectedItem).Output);}}
    public Visibility BusyVisibility {get{return busy?Visibility.Visible:Visibility.Collapsed;}}
    public Visibility ProgressVisibility {get{return busy?Visibility.Visible:Visibility.Collapsed;}}
    public double Progress {get{return total==0?0:100.0*(finished+(busy?slots.Sum(x=>x.Row==null?0:x.Row.Step/6.0):0))/total;}}
    public string Message {get{return message;}set{message=value;Changed("Message");}}
    public string PairSummary {get{return summary;}}
    public bool UseSubfolder {get{return subfolder;}set{subfolder=value;Changed("UseSubfolder","CanNameFolder","SaveHint","SaveError");}}
    public string SubfolderName {get{return subfolderName;}set{subfolderName=value;Changed("SubfolderName","SaveHint","SaveError");}}
    public string SaveHint {get{
        string error=subfolder?OutputOptions.Validate(subfolderName):null;
        if(error!=null)return error;
        return (subfolder?"结果位置：新版所在文件夹 / "+subfolderName+"。":"结果保存在各新版文件旁。")+"有修订生成 Redline；无差别生成 TXT 记录；重名自动编号。";
    }}
    public RedlineModel() {OldFiles=new ObservableCollection<FileItem>();NewFiles=new ObservableCollection<FileItem>();OldChoices=new ObservableCollection<Choice>();Pairs=new ObservableCollection<Pair>();timer.Interval=TimeSpan.FromMilliseconds(180);timer.Tick+=(s,e)=>Poll();}
    T Find<T>(string name) where T:FrameworkElement {return (T)Window.FindName(name);}
    public void Wire(Window window) {
        Window=window;Window.DataContext=this;Dress();Window.SizeChanged+=(s,e)=>Arrange(false);
        Window.Closing+=(s,e)=>{
            if(busy&&!Ui.Sheet.Ask(Window,veil,"停止比对并关闭？","正在进行的比对和剩余任务会停止，已经生成的结果会保留。","停止并关闭","继续比对")){e.Cancel=true;return;}
            if(busy)Cancel();
        };
        Window.Closed+=(s,e)=>TempFiles.DeleteSession(session);
        TempFiles.DeleteOldSessions(Path.GetDirectoryName(session));
        using(var stream=Assembly.GetExecutingAssembly().GetManifestResourceStream("app.ico")) {Window.Icon=BitmapFrame.Create(stream,BitmapCreateOptions.None,BitmapCacheOption.OnLoad);}
    }
    // Connects the controls of the current look. Runs again after the look changes.
    void Dress() {
        grid=Find<DataGrid>("PairsGrid");oldList=Find<ListBox>("OldList");newList=Find<ListBox>("NewList");
        wells=Find<Grid>("Wells");veil=Find<Border>("Veil");
        grid.LoadingRow+=(s,e)=>{if(DateTime.Now<appear)Ui.Motion.Rise(e.Row,8,Math.Min(e.Row.GetIndex(),8)*40);};
        Arrange(false);
        foreach(string side in new[]{"Old","New"}) {
            bool isOld=side=="Old";
            Find<Button>("Add"+side).Click+=(s,e)=>Choose(isOld);
            Find<Button>("Remove"+side).Click+=(s,e)=>Remove(isOld);
            Border drop=Find<Border>(side+"Drop");
            drop.PreviewDragOver+=(s,e)=> {e.Effects=CanEdit && e.Data.GetDataPresent(DataFormats.FileDrop)?DragDropEffects.Copy:DragDropEffects.None;e.Handled=true;if(CanEdit)drop.BorderBrush=(Brush)Window.FindResource("Accent");};
            Brush rest=drop.BorderBrush;drop.DragLeave+=(s,e)=>drop.BorderBrush=rest;
            drop.PreviewDrop+=(s,e)=> {drop.BorderBrush=rest;if(CanEdit && e.Data.GetDataPresent(DataFormats.FileDrop))AddFiles((string[])e.Data.GetData(DataFormats.FileDrop),isOld);e.Handled=true;};
        }
        oldList.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete && CanEdit){Remove(true);e.Handled=true;}};
        newList.PreviewKeyDown+=(s,e)=>{if(e.Key==Key.Delete && CanEdit){Remove(false);e.Handled=true;}};
        Find<Button>("LookSwitch").Click+=(s,e)=>SwitchLook();
        Find<Button>("Start").Click+=(s,e)=>Begin();Find<Button>("Cancel").Click+=(s,e)=>Cancel();
        Find<Button>("Clear").Click+=(s,e)=>{OldFiles.Clear();NewFiles.Clear();Refresh();};
        Find<Button>("OpenOutput").Click+=(s,e)=>OpenOutput();grid.SelectionChanged+=(s,e)=>Changed("CanOpen");
        grid.MouseDoubleClick+=(s,e)=>{if(CanOpen)OpenOutput();};
    }
    void SwitchLook() {
        if(!CanEdit)return;
        int row=grid.SelectedIndex;var picked=oldList.SelectedItems.Cast<object>().ToArray();var pickedNew=newList.SelectedItems.Cast<object>().ToArray();
        // The old lists let go of their rows while they are taken down; that must not count as a new choice.
        var rows=Pairs.Select(p=>new {Pair=p,p.OldIndex,p.OnChoice}).ToArray();foreach(var r in rows)r.Pair.OnChoice=null;
        string error=Look.Switch(Window,"MainWindow.xaml",false,()=>{Dress();Window.UpdateLayout();});
        Window.Dispatcher.Invoke(new Action(()=>{}),DispatcherPriority.Loaded);
        foreach(var r in rows){if(r.Pair.OldIndex!=r.OldIndex)r.Pair.OldIndex=r.OldIndex;r.Pair.OnChoice=r.OnChoice;}
        grid.SelectedIndex=row;foreach(var item in picked)oldList.SelectedItems.Add(item);foreach(var item in pickedNew)newList.SelectedItems.Add(item);
        if(error!=null)Alert("未能保存界面选择",error);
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
    Grid wells;Border veil;DateTime appear;
    // The drop areas fill the page until files are added, then make room for the pairs.
    void Arrange(bool animate) {
        if(Window==null)return;
        bool empty=OldFiles.Count+NewFiles.Count==0;double height=Window.ActualHeight>0?Window.ActualHeight:Window.Height;
        Find<StackPanel>("PairHead").Visibility=empty?Visibility.Collapsed:Visibility.Visible;
        Ui.Motion.Height(wells,empty?Math.Max(300,height-206):Math.Max(156,height*0.24),animate);
    }
    void Refresh() {
        appear=DateTime.Now.AddMilliseconds(700);
        // Keep manual choices and finished results; only the remaining files are matched automatically.
        // Copy the values first: clearing the lists can reset the rows through their bindings.
        string[] oldPaths=OldFiles.Select(f=>f.FullPath).ToArray(),newPaths=NewFiles.Select(f=>f.FullPath).ToArray();
        var before=Pairs.ToDictionary(p=>p.NewPath,p=>new {p.OldPath,p.Output,p.Manual,p.State,p.Status,p.Detail,p.Selected},StringComparer.OrdinalIgnoreCase);
        int[] matches=newPaths.Select(path=>before.ContainsKey(path)&&before[path].OldPath!=null&&(before[path].Manual||before[path].State=="success"||before[path].State=="error")
            ?Array.FindIndex(oldPaths,o=>string.Equals(o,before[path].OldPath,StringComparison.OrdinalIgnoreCase)):-1).ToArray();
        bool[] kept=matches.Select(m=>m>=0).ToArray();
        int[] freeOld=Enumerable.Range(0,oldPaths.Length).Except(matches).ToArray(),freeNew=Enumerable.Range(0,newPaths.Length).Where(i=>!kept[i]).ToArray();
        int[] suggested=MatchFiles.Suggest(freeOld.Select(i=>oldPaths[i]).ToArray(),freeNew.Select(i=>newPaths[i]).ToArray());
        for(int i=0;i<freeNew.Length;i++)matches[freeNew[i]]=suggested[i]<0?-1:freeOld[suggested[i]];
        int finishedRows=0;
        Pairs.Clear();OldChoices.Clear();OldChoices.Add(new Choice {Index=-1,Label="请选择对应旧版"});
        for(int i=0;i<OldFiles.Count;i++)OldChoices.Add(new Choice {Index=i,Label=OldFiles[i].Name+(OldFiles.Count(f=>string.Equals(f.Name,OldFiles[i].Name,StringComparison.OrdinalIgnoreCase))>1?"  ("+OldFiles[i].DirectoryName+")":""),Path=OldFiles[i].FullPath});
        for(int i=0;i<NewFiles.Count;i++) {
            var p=new Pair {NewPath=NewFiles[i].FullPath,OldIndex=matches[i],OldPath=matches[i]<0?null:OldFiles[matches[i]].FullPath};
            p.SetStatus(matches[i]<0?"待手动配对":"已建议配对",matches[i]<0?"pending":"ready");
            if(before.ContainsKey(newPaths[i]))p.Selected=before[newPaths[i]].Selected;
            if(kept[i]){
                var old=before[newPaths[i]];p.Manual=old.Manual;p.Output=old.Output;p.SetStatus(old.Status,old.State,old.Detail);
                // Finished rows are unticked so that starting again only runs the others.
                if(old.State=="success"){p.Selected=false;finishedRows++;}
            }
            p.OnChoice=row=>{row.Output=null;row.Manual=row.OldIndex>=0;Changed("CanOpen");row.OldPath=row.OldIndex<0?null:OldFiles[row.OldIndex].FullPath;row.SetStatus(row.OldIndex<0?"待手动配对":"已调整配对",row.OldIndex<0?"pending":"ready");UpdateSummary();};Pairs.Add(p);
        }
        UpdateSummary();Message=(finishedRows>0?"已完成的 "+finishedRows+" 组保留结果并取消勾选，如需重新比对请再次勾选。":"");Changed("CanOpen","CanStart","HasFiles");Arrange(true);
    }
    void UpdateSummary(){summary=Pairs.Count==0?"添加新版文件后自动配对":Pairs.Count(p=>p.OldIndex<0)==0?Pairs.Count+" 组":Pairs.Count+" 组，"+Pairs.Count(p=>p.OldIndex<0)+" 组待选择旧版";Changed("PairSummary");}
    void SetBusy(bool value){busy=value;Changed("CanEdit","CanStart","CanNameFolder","BusyVisibility","ReadyVisibility","ProgressVisibility","Progress");}
    readonly List<string> errors=new List<string>();
    readonly List<string> tries=new List<string>(); // Every failed run, also those a retry fixed.
    Window Notice(string title,string text,bool success){return Ui.Sheet.Create(Window,veil,title,text,success);}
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
        batchSubfolder=UseSubfolder;batchFolder=SubfolderName;total=selected.Length;finished=failed=unchanged=commentOnly=0;queue.Clear();
        foreach(var p in selected){p.Output=null;p.SetStatus("等待比对","ready");queue.Enqueue(p);}
        errors.Clear();tries.Clear();retries.Clear();retrying=false;peak=retried=0;
        limit=Math.Min(total,Parallel);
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
        string prefix=retrying?"单独重试":"正在比对";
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
                info.UseShellExecute=false;info.CreateNoWindow=true;info.WorkingDirectory=folder;slot.Worker=Process.Start(info);slot.Group=new ProcessJob(slot.Worker);
            }
            slot.Started=slot.PhaseAt=DateTime.Now;slot.Phase="启动比对进程";row.Advance(1);if(limit==1)grid.ScrollIntoView(row);
        }catch(Exception ex){Fail(slot,"启动失败："+ex.Message);}
    }
    static void Signal(string previous,string next){
        File.WriteAllText(previous+".tmp",next);
        File.Move(previous+".tmp",previous+".next");
    }
    Dictionary<string,object> Read(string file){using(var s=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))using(var r=new StreamReader(s,Encoding.UTF8))return json.Deserialize<Dictionary<string,object>>(r.ReadToEnd());}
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
            // A failed read keeps the last known phase; it must never restart the timeout from the job start.
            try{var p=Read(job+".phase");var at=DateTime.Parse((string)p["At"]);slot.Phase=(string)p["Phase"];slot.PhaseAt=at;}catch{}
            string phase=slot.Phase;
            row.Advance(phase=="打开旧版文档"?2:phase=="打开新版文档"?3:phase=="比较文档"?4:phase.StartsWith("保存")?5:1);
            if((DateTime.Now-slot.PhaseAt).TotalSeconds<=(phase=="比较文档"?600:90))return;
            if(!File.Exists(job+".result")){Fail(slot,"超时："+phase);return;}
            StopOwned(slot);exited=true;
        }
        var r=Read(job+".result");
        if(!Convert.ToBoolean(r["Success"])){Fail(slot,Convert.ToString(r["Error"]));return;}
        row.Output=(string)r["Output"];
        bool same=Convert.ToBoolean(r["NoDifference"]);
        bool comments=Convert.ToBoolean(r["CommentsOnly"]);
        row.SetStatus(same?"无差别":comments?"仅批注不同":"存在修订","success",comments?"正文等内容无修订，新旧批注不同。请对照原文件核对批注。\n"+row.Output:row.Output);
        if(comments)commentOnly++;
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
        tries.Add(row.NewName+" — "+error);
        // Word can fail once for no lasting reason, so every pair gets a second run in a fresh instance.
        if(!retrying&&!error.StartsWith("文档受密码保护")){
            retries.Enqueue(row);row.SetStatus("待单独重试","pending",error);
        }else{
            row.SetStatus("比对失败","error",error);
            errors.Add(row.NewName+" — "+error);failed++;finished++;
        }
    }
    void StopOwned(Slot slot){
        if(slot.Group!=null)slot.Group.Kill();
        try{if(slot.Worker!=null&&!slot.Worker.HasExited){slot.Worker.Kill();slot.Worker.WaitForExit(2000);}}catch{}
        try{var o=Read(slot.Owner+".owner");using(var p=Process.GetProcessById(Convert.ToInt32(o["Id"])))if(p.ProcessName.Equals("WINWORD",StringComparison.OrdinalIgnoreCase)&&p.StartTime.Ticks==Convert.ToInt64(o["Ticks"]))p.Kill();}catch{}
        TempFiles.DeleteOutput(slot.Job);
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
        timer.Stop();SetBusy(false);Message="已完成："+(finished-failed-unchanged-commentOnly)+" 组存在修订，"+(commentOnly>0?commentOnly+" 组仅批注不同，":"")+unchanged+" 组无差别"+(failed>0?"，"+failed+" 组失败（悬停状态查看原因）":"")+(failed==finished?"。":"。结果已保存"+(batchSubfolder?"到各新版目录下的「"+batchFolder+"」。":"在各新版文件旁。"));
        if(retried>0)Message+=" 已单独重试 "+retried+" 组。";
        var first=Pairs.FirstOrDefault(p=>p.Selected&&File.Exists(p.Output));if(first!=null)grid.SelectedItem=first;Changed("CanOpen");
        if(testDirectory!=null){File.WriteAllText(Path.Combine(testDirectory,"batch-result.json"),json.Serialize(new {Total=total,Peak=peak,Retried=retried,Failed=failed,Unchanged=unchanged,Errors=tries,Message=Message,Statuses=Pairs.Select(p=>p.Status).ToArray(),Outputs=Pairs.Select(p=>p.Output).ToArray()}));Program.ExitCode=failed==0?0:1;Window.Close();}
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
            app.Resources=(ResourceDictionary)Ui.Motion.Load("Theme.xaml");window=(Window)Ui.Motion.Load("MainWindow.xaml");Look.Frame(window,false);
            var model=new RedlineModel();model.Wire(window);
            window.SourceInitialized+=(s,e)=>{try{int rounded=2;DwmSetWindowAttribute(new WindowInteropHelper(window).Handle,33,ref rounded,4);}catch{}};
            bool shown=false; // Raised again when the look changes; only the first time counts.
            window.ContentRendered+=(s,e)=>{if(shown)return;shown=true;
                try{
                    if(args.Length>0&&args[0]=="/dialogpreview"){
                        var preview=model.PreviewNotice();preview.ContentRendered+=(a,b)=>{var wait=new DispatcherTimer {Interval=TimeSpan.FromMilliseconds(900)};wait.Tick+=(c,d)=>{wait.Stop();Screenshot(preview,args[1]);preview.Close();};wait.Start();};preview.ShowDialog();window.Close();return;
                    }
                    if(args.Length>0&&args[0]=="/batchtest"){if(args.Length>3)model.Parallel=int.Parse(args[3]);model.BatchTest(args[1],args.Length>2?args[2]:"off");return;}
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
    static void Screenshot(Window window,string file){window.UpdateLayout();var content=(FrameworkElement)window.Content;var bmp=new RenderTargetBitmap((int)content.ActualWidth,(int)content.ActualHeight,96,96,PixelFormats.Pbgra32);var visual=new DrawingVisual();using(var dc=visual.RenderOpen()){dc.DrawRectangle(window.Background,null,new Rect(0,0,content.ActualWidth,content.ActualHeight));dc.DrawRectangle(new VisualBrush(content) {ViewboxUnits=BrushMappingMode.Absolute,Viewbox=new Rect(0,0,content.ActualWidth,content.ActualHeight)},null,new Rect(0,0,content.ActualWidth,content.ActualHeight));}bmp.Render(visual);var encoder=new PngBitmapEncoder();encoder.Frames.Add(BitmapFrame.Create(bmp));using(var stream=File.Create(file))encoder.Save(stream);}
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
        string root=Path.Combine(Path.GetTempPath(),"WordRedline-selftest-"+Guid.NewGuid().ToString("N"));
        try{
            Directory.CreateDirectory(root+"\\old");Directory.CreateDirectory(root+"\\new");
            Func<string,string> make=name=>{string file=Path.Combine(root,name);File.WriteAllText(file,"");return file;};
            m.AddFiles(new[]{make("old\\增资协议.docx"),make("old\\公司章程.docx"),make("old\\备忘录甲.docx")},true);
            m.AddFiles(new[]{make("new\\增资协议.docx"),make("new\\公司章程.docx"),make("new\\完全不同的名字.docx")},false);
            Assert(m.Pairs[0].OldIndex==0&&m.Pairs[1].OldIndex==1,"suggested pairs");
            m.Pairs[2].OldIndex=2;m.Pairs[0].Output="result.docx";m.Pairs[0].SetStatus("存在修订","success","result.docx");m.Pairs[1].Selected=false;
            m.AddFiles(new[]{make("old\\股东协议.docx")},true);m.AddFiles(new[]{make("new\\股东协议.docx")},false);
            Assert(m.Pairs[2].OldIndex==2&&m.Pairs[2].Status=="已调整配对"&&m.Pairs[2].Selected,"manual pair kept");
            Assert(m.Pairs[0].Output=="result.docx"&&m.Pairs[0].Status=="存在修订"&&!m.Pairs[0].Selected,"finished result kept");
            Assert(!m.Pairs[1].Selected&&m.Pairs[1].OldIndex==1,"tick kept");
            Assert(m.Pairs[3].OldIndex==3&&m.Pairs[3].Selected,"new file matched");
            m.OldFiles.RemoveAt(0);m.AddFiles(new string[0],true);
            Assert(m.Pairs[0].OldIndex==-1&&m.Pairs[0].Output==null&&m.Pairs[0].Status=="待手动配对","result dropped with its old file");
            Assert(m.Pairs[2].OldIndex==1&&m.Pairs[2].OldPath.EndsWith("备忘录甲.docx"),"manual pair follows its file");
        }finally{Directory.Delete(root,true);}
        File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"selftest-result.txt"),"PASS: matching, 17 folder-name cases, default output options and kept pairs");
    }
}
