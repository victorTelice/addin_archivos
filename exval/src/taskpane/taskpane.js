/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global console, document, Excel, Office */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.querySelectorAll('.tab').forEach(tab => {
        tab.addEventListener('click', () => {
            activateTab(tab.dataset.tab);
        });
        tab.addEventListener('keydown', (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                activateTab(tab.dataset.tab);
            }
        });
    });
    document.getElementById('run').addEventListener('click', run);
  }
});

export async function run() {
  try {
    await Excel.run(async (context) => {
      const tabla=document.getElementById("file_via").value;
      print(tabla);
      let result = await pyodide.runPythonAsync(`
        import sys
        sys.version
        
    `);
    console.log("Python version:", result); */
    });
  } catch (error) {
    console.error(error);
  }
} 
