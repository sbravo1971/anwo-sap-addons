using System;
using System.Windows.Forms;
namespace Installer.Business
{
	/// <summary>
	/// Summary description for ExtractFileController.
	/// </summary>
	public class ExtractFileController
	{
		public ExtractFileController()
		{
			//
			// TODO: Add constructor logic here
			//
		}
		public event EventHandler FileNotExists;

		public void Extract(string path)
		{
			System.Reflection.Assembly thisExe;
			thisExe = System.Reflection.Assembly.GetExecutingAssembly();
			ExtractFile(path,Business.Configuration.AddOn+".exe",thisExe);
			ExtractFile(path,Business.Configuration.AddOn+".pdb",thisExe);
			ExtractFile(path,"Interop.SAPbouiCOM.dll",thisExe);
			ExtractFile(path,"Interop.SAPbobsCOM.dll",thisExe);
            ExtractFile(path, "Form01.xml", thisExe);
            ExtractFile(path, "Form02.xml", thisExe);
            ExtractFile(path, "Form03.xml", thisExe);
            ExtractFile(path, "Form04.xml", thisExe);
            ExtractFile(path, "Form05.xml", thisExe);
            ExtractFile(path, "Form06.xml", thisExe);
            ExtractFile(path, "Form07.xml", thisExe);
            ExtractFile(path, "Form09.xml", thisExe);
            ExtractFile(path, "Form10.xml", thisExe);
			ExtractFile(path, "Form11.xml", thisExe);
			ExtractFile(path, "Form12.xml", thisExe);
            ExtractFile(path, "Form13.xml", thisExe);
            ExtractFile(path, "Form14.xml", thisExe);
            ExtractFile(path, "Form00.xml", thisExe);
            ExtractFile(path, "FormP.xml", thisExe);
            ExtractFile(path, "LogoPT3.jpg", thisExe);
            ExtractFile(path, "UpgradeLog.XML", thisExe);

			//RegistrarDLL(path,"RH4610KC4ME.dll");
		}
		private void RegistrarDLL(string path,string sFileName)
		{
			System.String sTargetPath = path + "\\" + sFileName;
			System.Diagnostics.Process proc = new System.Diagnostics.Process();
			proc.EnableRaisingEvents=false;
			proc.StartInfo.FileName="regsvr32";
			proc.StartInfo.Arguments="/s \""+sTargetPath+"\"";
			proc.Start();

		}
		private void ExtractFile(string path,string sFileName,System.Reflection.Assembly thisExe)
		{
			System.IO.FileStream AddonExeFile;
			System.String sTargetPath = path + "\\" + sFileName;
			System.String sSourcePath = path + "\\" + sFileName + ".tmp";
			System.IO.Stream file;
			file = thisExe.GetManifestResourceStream("Installer."+sFileName);
			// Create a tmp file first, after file is extracted change to exe
			if (System.IO.File.Exists(sSourcePath))
			{
				System.IO.File.Delete(sSourcePath);
			}
			AddonExeFile = System.IO.File.Create(sSourcePath);
			if (file == null)
			{
				if(FileNotExists!=null)
					FileNotExists(this,new EventArgs());
			}
			byte[] buffer;
			buffer = new byte[file.Length + 1];
			file.Read(buffer, 0, (int) (file.Length));
			AddonExeFile.Write(buffer, 0, (int) (file.Length));
			AddonExeFile.Close();
			if (System.IO.File.Exists(sTargetPath))
			{
				System.IO.File.Delete(sTargetPath);
			}
			// Change file extension to exe
			System.IO.File.Move(sSourcePath, sTargetPath);
			file.Close();
		}
	}
}
