using System;
using System.Diagnostics;
class Schedule {
 static void Main(string[] args) {
  string command="index.cjs";
  foreach(var a in args) command+=" \""+a.Replace("\"","\\\"")+"\"";
  var start=new ProcessStartInfo(@"C:\Program Files\nodejs\node.exe",command);
  start.WorkingDirectory=AppDomain.CurrentDomain.BaseDirectory;
  start.UseShellExecute=false;
  start.CreateNoWindow=true;
  using(var process=Process.Start(start)) process.WaitForExit();
 }
}
