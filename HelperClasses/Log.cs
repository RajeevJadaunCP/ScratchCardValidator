using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ScratchCardValidator.HelperClasses
{
    internal class Log
    {
        private static string filePath = $"LOGS\\Log_{DateTime.Now.ToString("dd-MM-yyyy")}.txt";
        public static void Msg(string message)
        {
            if (!Directory.Exists("LOGS"))
            {
                Directory.CreateDirectory("LOGS");
            }
            message = $"[{DateTime.Now.ToString("HH:mm:ss")}] -> {message}\n";
            if (!File.Exists(filePath))
            {
                using (StreamWriter writer = File.CreateText(filePath))
                {
                    writer.WriteLine(message);
                }
            }
            else
            {
                using (StreamWriter writer = File.AppendText(filePath))
                {
                    writer.WriteLine(message);
                }
            }
        }
    }
}
