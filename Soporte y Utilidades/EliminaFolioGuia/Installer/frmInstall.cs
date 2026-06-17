using System.Diagnostics;
using Microsoft.VisualBasic;
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Collections;
using System.Runtime.InteropServices;
using Microsoft.Win32;
//using System.Runtime.InteropServices;
using Microsoft.VisualBasic.CompilerServices;

////  SAP MANAGE DI API 2005 SDK Sample
////****************************************************************************
////
////  File:      frmInstall.vb
////
////  Copyright (c) SAP MANAGE
////
//// THIS CODE AND INFORMATION IS PROVIDED "AS IS" WITHOUT WARRANTY OF
//// ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING BUT NOT LIMITED TO
//// THE IMPLIED WARRANTIES OF MERCHANTABILITY AND/OR FITNESS FOR A
//// PARTICULAR PURPOSE.
////
////****************************************************************************
//// This sample creates an add-on installer for SBO.
//// An installation for SBO should be build in a spesific way.
//// 1) It should be able to accept a command line parameter from SBO.
////    This parameter is a string built from 2 strings devided by "|".
////    The first string is the path recommended by SBO for installation folder.
////    The second string is the location of "AddOnInstallAPI.dll".
////    For example, a command line parameter that looks like this:
////    "C:\MyAddon|C:\Program Files\SAP Manage\SAP Business One\AddOnInstallAPI.dll"
////    Means that the recommended installation folder for this addon is "C:\MyAddon"
////    and the location of "AddOnInstallAPI.dll" is -
////                 "C:\Program Files\SAP Manage\SAP Business One\AddOnInstallAPI.dll"
//// 2) When the installation is complete the installer must call the function
////    "EndInstall" from "AddOnInstallAPI.dll" to inform SBO the installation is complete.
////    This dll contains 3 functions that can be used during the installation.
////    The functions are:
////         1) EndInstall - Signals SBO that the installation is complete.
////         2) SetAddOnFolder - Use it if you want to change the installation folder.
////         3) RestartNeeded - Use it if your installation requires a restart, it will cause
////            the SBO application to close itself after the installation is complete.
////    All 3 functions return a 32 bit integer. There are 2 possible values for this integer.
////    0 - Success, 1 - Failure.
//// 3) The installer must be one executable file.
//// 4) After your installer is ready you need to create an add-on registration file.
////    In order to create it you have a utility - "Add-On Registration Data Creator"
////    you can find it in -
////       "..\SAP Manage\SAP Business One SDK\Tools\AddOnRegDataGen\AddOnRegDataGen.exe".
////    This utility creates a file with the extention 'ard', you will be asked to
////    point to this file when you register your addon.



namespace Installer
{
	public class frmInstall : System.Windows.Forms.Form
	{
		
		[STAThread]
		static void Main()
		{
			Application.Run(new frmInstall());
		}
		
		#region " Windows Form Designer generated code "
		
		public frmInstall() 
		{
			
			//This call is required by the Windows Form Designer.
			InitializeComponent();
			
			//Add any initialization after the InitializeComponent() call
			
		}
		
		//Form overrides dispose to clean up the component list.
		protected override void Dispose (bool disposing)
		{
			if (disposing)
			{
				if (!(components == null))
				{
					components.Dispose();
				}
			}
			base.Dispose(disposing);
		}
		
		//Required by the Windows Form Designer
		private System.ComponentModel.Container components = null;
		internal System.Windows.Forms.Button btnUninstall;
		internal System.Windows.Forms.Button cmdCancel;
		internal System.Windows.Forms.Button cmdInstall;
		private System.Windows.Forms.PictureBox pictureBox1;
		internal System.Windows.Forms.TextBox txtDest;
		internal System.IO.FileSystemWatcher FileWatcher;
		[System.Diagnostics.DebuggerStepThrough()]private void InitializeComponent ()
		{
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(frmInstall));
            this.FileWatcher = new System.IO.FileSystemWatcher();
            this.btnUninstall = new System.Windows.Forms.Button();
            this.cmdCancel = new System.Windows.Forms.Button();
            this.cmdInstall = new System.Windows.Forms.Button();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.txtDest = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.FileWatcher)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.SuspendLayout();
            // 
            // FileWatcher
            // 
            this.FileWatcher.EnableRaisingEvents = true;
            this.FileWatcher.SynchronizingObject = this;
            this.FileWatcher.Renamed += new System.IO.RenamedEventHandler(this.FileWatcher_Renamed);
            // 
            // btnUninstall
            // 
            this.btnUninstall.Location = new System.Drawing.Point(504, 152);
            this.btnUninstall.Name = "btnUninstall";
            this.btnUninstall.Size = new System.Drawing.Size(96, 23);
            this.btnUninstall.TabIndex = 16;
            this.btnUninstall.Text = "Desinstalar";
            this.btnUninstall.Visible = false;
            this.btnUninstall.Click += new System.EventHandler(this.btnUninstall_Click);
            // 
            // cmdCancel
            // 
            this.cmdCancel.Location = new System.Drawing.Point(96, 152);
            this.cmdCancel.Name = "cmdCancel";
            this.cmdCancel.Size = new System.Drawing.Size(120, 23);
            this.cmdCancel.TabIndex = 15;
            this.cmdCancel.Text = "Cancelar";
            this.cmdCancel.Visible = false;
            this.cmdCancel.Click += new System.EventHandler(this.cmdCancel_Click);
            // 
            // cmdInstall
            // 
            this.cmdInstall.Location = new System.Drawing.Point(0, 152);
            this.cmdInstall.Name = "cmdInstall";
            this.cmdInstall.Size = new System.Drawing.Size(96, 23);
            this.cmdInstall.TabIndex = 11;
            this.cmdInstall.Text = "Instalar";
            this.cmdInstall.Visible = false;
            this.cmdInstall.Click += new System.EventHandler(this.cmdInstall_Click);
            // 
            // pictureBox1
            // 
            this.pictureBox1.Image = ((System.Drawing.Image)(resources.GetObject("pictureBox1.Image")));
            this.pictureBox1.Location = new System.Drawing.Point(0, 0);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(600, 146);
            this.pictureBox1.TabIndex = 18;
            this.pictureBox1.TabStop = false;
            // 
            // txtDest
            // 
            this.txtDest.Enabled = false;
            this.txtDest.Location = new System.Drawing.Point(224, 144);
            this.txtDest.Name = "txtDest";
            this.txtDest.Size = new System.Drawing.Size(328, 20);
            this.txtDest.TabIndex = 12;
            this.txtDest.Visible = false;
            // 
            // frmInstall
            // 
            this.AutoScaleBaseSize = new System.Drawing.Size(5, 13);
            this.ClientSize = new System.Drawing.Size(594, 176);
            this.Controls.Add(this.pictureBox1);
            this.Controls.Add(this.btnUninstall);
            this.Controls.Add(this.cmdCancel);
            this.Controls.Add(this.txtDest);
            this.Controls.Add(this.cmdInstall);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "frmInstall";
            this.Text = "Instalando Add-On Anwo (Módulo Prórrogas de cheques). Espere un momento...";
            this.Load += new System.EventHandler(this.frmInstall_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FileWatcher)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

		}
		
		#endregion
		
		#region "Data members"
		
		private string strDll; // The path of "AddOnInstallAPI.dll"
		private string strDest; // Installation target path
		private bool bFileCreated; // True if the file was created
		#endregion
		
		#region "Declarations"
		// Declaring the functions inside "AddOnInstallAPI.dll"
		
		//EndInstall - Signals SBO that the installation is complete.
        [DllImport("AddOnInstallAPI_x64.dll", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
		public static extern int EndInstallEx(string str, bool b);
		//EndUnInstall - Signals SBO that the uninstallation is complete.
        [DllImport("AddOnInstallAPI_x64.dll", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
		public static extern int EndUninstall(string str, bool b);
		//SetAddOnFolder - Use it if you want to change the installation folder.
        [DllImport("AddOnInstallAPI_x64.dll", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
		public static extern int SetAddOnFolder(string srrPath);
		//RestartNeeded - Use it if your installation requires a restart, it will cause
		//the SBO application to close itself after the installation is complete.
        [DllImport("AddOnInstallAPI_x64.dll", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
		public static extern int RestartNeeded();
		//the SBO application to close itself after the installation is complete.
        [DllImport("AddOnInstallAPI_x64.dll", ExactSpelling = true, CharSet = CharSet.Ansi, SetLastError = true)]
		public static extern int B1Info(ref string lpBuffer, int length);
		
		#endregion
		
		#region "Methods"
		
		// Read the addon path from the registry
		public string ReadPath()
		{
			string returnValue;
			string sAns;
			string sErr = "";
			
			sAns = RegValue(RegistryHive.LocalMachine, "SOFTWARE", Business.Configuration.AddOn, ref sErr);
			returnValue = sAns;
			if (!(sAns != ""))
			{
				MessageBox.Show("This error occurred: " + sErr);
			}
			return returnValue;
		}
		
		// This Function reads values to the registry
		public string RegValue(RegistryHive Hive, string Key, string ValueName, ref string ErrInfo)
		{
			
			RegistryKey objParent = null;
			RegistryKey objSubkey;
			string sAns = "";
			switch (Hive)
			{
				case RegistryHive.ClassesRoot:
					
					objParent = Registry.ClassesRoot;
					break;
				case RegistryHive.CurrentConfig:
					
					objParent = Registry.CurrentConfig;
					break;
				case RegistryHive.CurrentUser:
					
					objParent = Registry.CurrentUser;
					break;
				case RegistryHive.DynData:
					
					objParent = Registry.DynData;
					break;
				case RegistryHive.LocalMachine:
					
					objParent = Registry.LocalMachine;
					break;
				case RegistryHive.PerformanceData:
					
					objParent = Registry.PerformanceData;
					break;
				case RegistryHive.Users:
					
					objParent = Registry.Users;
					break;
					
			}
			
			try
			{
				objSubkey = objParent.OpenSubKey(Key);
				//if can't be found, object is not initialized
				if (objSubkey != null)
				{
					sAns = (objSubkey.GetValue(ValueName).ToString());
				}
				
			}
			catch (Exception ex)
			{
				
				ErrInfo = ex.Message;
			}
			finally
			{
				
				//if no error but value is empty, populate errinfo
				if (ErrInfo == "" && sAns == "")
				{
					ErrInfo = "No value found for requested registry key";
				}
			}
			return sAns;
		}
		
		// This Function writes values to the registry
		public bool WriteToRegistry(RegistryHive ParentKeyHive, string SubKeyName, string ValueName, object Value)
		{
			
			RegistryKey objSubKey;
			//			string sException;
			RegistryKey objParentKey = null;
			//			bool bAns;
			
			try
			{
				
				switch (ParentKeyHive)
				{
					case RegistryHive.ClassesRoot:
						
						objParentKey = Registry.ClassesRoot;
						break;
					case RegistryHive.CurrentConfig:
						
						objParentKey = Registry.CurrentConfig;
						break;
					case RegistryHive.CurrentUser:
						
						objParentKey = Registry.CurrentUser;
						break;
					case RegistryHive.DynData:
						
						objParentKey = Registry.DynData;
						break;
					case RegistryHive.LocalMachine:
						
						objParentKey = Registry.LocalMachine;
						break;
					case RegistryHive.PerformanceData:
						
						objParentKey = Registry.PerformanceData;
						break;
					case RegistryHive.Users:
						
						objParentKey = Registry.Users;
						break;
				}
				
				//Open
				objSubKey = objParentKey.OpenSubKey(SubKeyName, true);
				//create if doesn't exist
				if (objSubKey == null)
				{
					objSubKey = objParentKey.CreateSubKey(SubKeyName);
				}
				
				
				objSubKey.SetValue(ValueName, Value);
				//				bAns = true;
			}
			catch (Exception)
			{
				//				bAns = false;
				
			}
			
			return true;
			
		}
		private void _extractor_FileNotExists(object sender, EventArgs e)
		{
			MessageBox.Show("The project is missing '"+Business.Configuration.AddOn+".exe' as an embeded resource, please read the ReadMe.html, in this sample folder, for further info...");
			this.Close();
			GC.Collect();					
			Application.Exit();
		}
		// This function extracts the given add-on into the path specified
		private void ExtractFiles (string path)
		{
			try
			{
				Business.ExtractFileController _extractor=new Business.ExtractFileController();
				_extractor.FileNotExists+=new EventHandler(_extractor_FileNotExists);
				_extractor.Extract(path);
				_extractor=null;
			}
			catch (Exception ex)
			{
				MessageBox.Show(ex.Message);
			}
		}

		


		// This procedure delets the addon files
		private void UnInstall ()
		{
			string path;
			path = ReadPath(); // Reads the addon path from the registry
			if (path != "")
			{
				try
				{
					// Delete the addon EXE file
					/*
					if(System.IO.Directory.Exists(path))
					{
						System.IO.Directory.Delete(path,true);
					}
					else
					{
						MessageBox.Show(path +" was not found");
					}
					*/
					/*
					if (System.IO.File.Exists(path + "\\"+Business.Configuration.AddOn+".exe"))
					{	
						

						System.IO.File.Delete(path + "\\"+Business.Configuration.AddOn+".exe");
						MessageBox.Show(path + "\\"+Business.Configuration.AddOn+".exe was deleted");
						EndUninstall("", true); // Finished Uninstalling
					}
					else
					{
						MessageBox.Show(path + "\\"+Business.Configuration.AddOn+".exe was not found");
					}*/
				}
				catch(Exception ex)
				{
					MessageBox.Show(ex.Message);
				}
			}
			else
			{
				MessageBox.Show("Path not found");
			}
			// Terminate the application
			EndUninstall("",true);
			GC.Collect();
			ProjectData.EndApp();
		}
		
		// This procedure copies the addon exe file to the installation folder
		private void Install ()
		{
			try
			{
				Environment.CurrentDirectory = strDll; // For Dll function calls will work
				
				//if (chkDefaultFolder.Checked == false) // Change the installation folder
			{
					
				SetAddOnFolder(strDest);
				//	strDest = txtDest.Text;
			}
				
				if (!(System.IO.Directory.Exists(strDest)))
				{
					System.IO.Directory.CreateDirectory(strDest); // Create installation folder
				}
				
				FileWatcher.Path = strDest;
				FileWatcher.EnableRaisingEvents = true;
				
				ExtractFiles(strDest); // Extract add-on to installation folder
				
				bFileCreated = false;
				
				/*while ((bFileCreated == false) ||(System.IO.File.Exists(strDest + "\\"+Business.Configuration.AddOn+".exe") == false))
				{
					Application.DoEvents();
					//Don't continue running until the file is copied...
				}*/
				
				//if (chkRestart.Checked)
			{
				//	RestartNeeded(); // Inform SBO the restart is needed
			}
				EndInstallEx("", true); // Inform SBO the installation ended successfully
				//Write installation Folder to registry
				bool bAns;
				
				bAns = WriteToRegistry(RegistryHive.LocalMachine, "SOFTWARE", Business.Configuration.AddOn, strDest);
				
				//MessageBox.Show("Installation ended successfully", "Installation ended successfully", MessageBoxButtons.OK, MessageBoxIcon.Information);
				System.Windows.Forms.Application.Exit(); // Exit the installer
			}
			catch (Exception ex)
			{
				//				Interaction.MsgBox(ex.Message, MsgBoxStyle.Information, "Addon Installer");
				MessageBox.Show(ex.Message);
			}
		}
		
		#endregion
		
		#region "Events"
		private void frmInstall_Load (System.Object sender, System.EventArgs e)
		{
			try
			{
				//				MessageBox.Show("TEST");
				//Dim strAppPath As String
				
				// The command line parameters, seperated by '|' will be broken to this array
				string[] strCmdLineElements = new string[3];
				
				string strCmdLine; // The whole command line
				
				int NumOfParams; //The number of parameters in the command line (should be 2)
				
				
				NumOfParams = Environment.GetCommandLineArgs().Length;
				//MessageBox.Show("TEST");
				switch(NumOfParams)
				{
					case 1:
						strCmdLine = Environment.GetCommandLineArgs().GetValue(0).ToString();
						if (strCmdLine.ToUpper() == "/U")
						{
							UnInstall();
						}
						break;
					case 2:
				
						strCmdLine = Environment.GetCommandLineArgs().GetValue(1).ToString();
						if (strCmdLine.ToUpper() == "/U")
						{
							UnInstall();
						}
						strCmdLineElements = strCmdLine.Split("|".ToCharArray());
					
						// Get Install destination Folder
						strDest = strCmdLineElements.GetValue(0).ToString();
						//txtDest.Text = strDest;
					
						// Get the "AddOnInstallAPI.dll" path
						strDll = strCmdLineElements.GetValue(1).ToString();
						strDll = strDll.Remove((strDll.Length - 19), 19); // Only the path is needed
						Install();
						break;
					default:
						MessageBox.Show("This installer must be run from Sap Business One", "Incorrect installation", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
						System.Windows.Forms.Application.Exit();
						break;
				}
			}
			catch (Exception ex)
			{
				ShowError(ex);
			}
		}
		
		private void cmdInstall_Click (System.Object sender, System.EventArgs e)
		{
			Install();
		}
		private void chkDefaultFolder_CheckedChanged (System.Object sender, System.EventArgs e)
		{
			//txtDest.Enabled = !(chkDefaultFolder.Checked);
		}
		
		// This event happens when the addon exe file is renamed to exe extention
		private void FileWatcher_Renamed (object sender, System.IO.RenamedEventArgs e)
		{
			bFileCreated = true;
			FileWatcher.EnableRaisingEvents = false;
		}
		
		public void ShowError (Exception ex)
		{
			//Interaction.MsgBox(ex.Message + Constants.vbNewLine + "Source:" + ex.StackTrace, MsgBoxStyle.Information, "Addon Installer");
			MessageBox.Show(ex.Message);
		}
		#endregion
		
		private void cmdCancel_Click (System.Object sender, System.EventArgs e)
		{
			EndInstallEx("", false); // Inform SBO the installation was not complete
			MessageBox.Show("Installation was canceled", "Installation was canceled", MessageBoxButtons.OK, MessageBoxIcon.Information);
			System.Windows.Forms.Application.Exit(); // Exit the installer
		}

		private void btnUninstall_Click(object sender, System.EventArgs e)
		{
			UnInstall();
		}

		

		
	}
	
	
}
