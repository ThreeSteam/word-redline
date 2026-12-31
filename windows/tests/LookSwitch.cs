using System;using System.IO;using System.Linq;using System.Windows;using System.Windows.Controls;using System.Windows.Threading;using System.Windows.Media;using System.Windows.Media.Imaging;
public static class T {
 static void Log(object s){File.AppendAllText("log.txt",s+"\n");}
 static void Wait(int ms){var f=new DispatcherFrame();var t=new DispatcherTimer(DispatcherPriority.Background){Interval=TimeSpan.FromMilliseconds(ms)};t.Tick+=(s,e)=>{t.Stop();f.Continue=false;};t.Start();Dispatcher.PushFrame(f);}
 static void Shot(Window w,string f){var c=(FrameworkElement)w.Content;var b=new RenderTargetBitmap((int)c.ActualWidth,(int)c.ActualHeight,96,96,PixelFormats.Pbgra32);b.Render(c);var p=new PngBitmapEncoder();p.Frames.Add(BitmapFrame.Create(b));using(var s=File.Create(f))p.Save(s);}
 static string D(RedlineModel m,Window w){Func<string,ListBox> l=n=>(ListBox)w.FindName(n);var g=(DataGrid)w.FindName("PairsGrid");
  return string.Join("\n",m.Pairs.Select(p=>p.NewName+"|"+p.OldIndex+"|"+p.OldPath+"|"+p.Manual+"|"+p.State+"|"+p.Status+"|"+p.Selected+"|"+p.Output))+"\nrow="+g.SelectedIndex+" old="+l("OldList").SelectedItems.Count+" new="+l("NewList").SelectedItems.Count+" files="+m.OldFiles.Count+"/"+m.NewFiles.Count+" sub="+m.UseSubfolder+":"+m.SubfolderName+" open="+m.CanOpen;}
 [STAThread] public static int Main(string[] a){try{
  var app=new Application();app.Resources=(ResourceDictionary)Ui.Motion.Load("Theme.xaml");var w=(Window)Ui.Motion.Load("MainWindow.xaml");Look.Frame(w,false);var m=new RedlineModel();m.Wire(w);
  bool once=false;w.ContentRendered+=(s,e)=>{if(once)return;once=true;try{
   m.AddFiles(Directory.GetFiles(a[0]+"\\old").Take(6),true);m.AddFiles(Directory.GetFiles(a[0]+"\\new","*.docx").Take(6),false);Log("added");Wait(900);Log("waited");
   m.Pairs[1].OldIndex=4;m.Pairs[2].OldIndex=-1;m.Pairs[0].Output=a[0]+"\\new\\body.docx";m.Pairs[0].SetStatus("存在修订","success","d");m.Pairs[3].Selected=false;m.UseSubfolder=true;m.SubfolderName="归档";
   ((DataGrid)w.FindName("PairsGrid")).SelectedIndex=0;((ListBox)w.FindName("NewList")).SelectedIndex=2;Wait(400);
   string before=D(m,w);Log(before+"\n");
   for(int i=0;i<7;i++){var t=System.Diagnostics.Stopwatch.StartNew();((Button)w.FindName("LookSwitch")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));long ms=t.ElapsedMilliseconds;Wait(600);string now=D(m,w);Log("switch "+i+" fluent="+Look.Fluent+" "+ms+"ms same="+(now==before)+" windows="+app.Windows.Count+" children="+((Grid)w.Content).Children.Count+"\n"+(now==before?"":now+"\n"));}
   GC.Collect();GC.WaitForPendingFinalizers();GC.Collect();long m0=GC.GetTotalMemory(true);for(int i=0;i<6;i++){((Button)w.FindName("LookSwitch")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Wait(320);}GC.Collect();GC.WaitForPendingFinalizers();GC.Collect();Log("heap "+m0/1024+" -> "+GC.GetTotalMemory(true)/1024+" KB after 20 more, same="+(D(m,w)==before)+"\n");
   m.Pairs[1].OldIndex=0;Log("choice still works manual="+m.Pairs[1].Manual+" "+m.Pairs[1].OldPath+"\n");((Button)w.FindName("Clear")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Log("cleared "+m.Pairs.Count+"\n");
  }catch(Exception x){Log(x);}w.Close();};
  app.Run(w);File.AppendAllText("log.txt","exited\n");return 0;}catch(Exception x){File.WriteAllText("log.txt",x.ToString());return 1;}}
}
