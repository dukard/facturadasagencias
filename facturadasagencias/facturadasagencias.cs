using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.ServiceProcess;
using System.Text;
using System.Threading.Tasks;

namespace facturadasagencias
{
    public partial class facturadasagencias : ServiceBase
    {
        public facturadasagencias()
        {
            InitializeComponent();
            iniciosender();
        }

        private void iniciosender()
        {
            agenda obj_agenda = new agenda();
            obj_agenda.Start();
        }


        protected override void OnStart(string[] args)
        {
        }

        protected override void OnStop()
        {
        }
    }
}
