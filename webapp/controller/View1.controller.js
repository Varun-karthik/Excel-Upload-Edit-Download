sap.ui.define([
  "sap/ui/core/mvc/Controller",
  "sap/ui/model/json/JSONModel",
  "sap/m/Column",
  "sap/m/Text",
  "sap/m/Input",
  "sap/m/ColumnListItem",
  "sap/m/MessageToast"
], function (Controller, JSONModel, Column, Text, Input, ColumnListItem, MessageToast) {
  "use strict";

  return Controller.extend("project3.controller.View1", {
    onFileUpload: function (oEvent) {
      var oFile = oEvent.getParameter("files")[0];
      if (!oFile) {
        MessageToast.show("Please choose an Excel file.");
        return;
      }
      var reader = new FileReader();
      reader.onload = function (e) { // Parse workbook 
        var workbook = XLSX.read(new Uint8Array(e.target.result), { type: "array" });

        // The below commented code is only for excel which has only 1 sheet in

        // // Take first sheet 
        var sheetName = workbook.SheetNames;
        var worksheet = workbook.Sheets[sheetName];
        // // Convert sheet to JSON (headers auto from first row) 
        var jsonData = XLSX.utils.sheet_to_json(worksheet);
        if (jsonData.length === 0) {
          MessageToast.show("Empty sheet.");
          return;
        }
        // Bind to model 
        var oModel = new JSONModel(jsonData);
        this.getView().setModel(oModel, "excelData");
        // this.byId("textArea").setValue(JSON.stringify(jsonData)); 
        // // Build table dynamically 
        var oTable = this.byId("excelTable");
        this.byId("excelForm").setVisible(true)
        this.byId("download").setVisible(true)
        
        // Get headers from first object keys 
        
        var headers = Object.keys(jsonData[0]);
        if (headers.length > 5) {
    headers = headers.slice(0, 5);
  }
        headers.forEach(h => {
          oTable.addColumn(new Column({ header: new Input({ value: h }) }));
        });
       oTable.bindItems({
          path: "excelData>/",
          template: new ColumnListItem({
            cells: headers.map(function (h) {
              return new Input({
                value: "{excelData>" + h + "}"
              });
            })
          })
        });
        MessageToast.show("Loaded " + jsonData.length + " rows from " + sheetName);
      }.bind(this);
      reader.readAsArrayBuffer(oFile);
    },
    DownloadPress: function () {
  var oTable = this.byId("excelTable");
  var oModel = oTable.getModel("excelData");   // use named model
  var aData = oModel.getProperty("/");         // get all rows

  // Collect column headers from the table
  var aColumns = oTable.getColumns().map(function (col) {
    return col.getHeader().getValue();
  });

  // Prepare data rows dynamically based on headers
  var aRows = aData.map(function (row) {
    return aColumns.map(function (h) {
      return row[h];   // pick value by header name
    });
  });

  // Combine headers + rows
  var aoa = [aColumns].concat(aRows);

  // Use SheetJS to create workbook
  var wb = XLSX.utils.book_new();
  var ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, "TableData");

  // Trigger download
  XLSX.writeFile(wb, "TableData.xlsx");
}
,


// handleUploadPress: function () {
//       var oFU = this.byId("fileUploader");
//       if (!oFU.getValue()) {
//         MessageToast.show("Select a file first.");
//         return;
//       }
//       oFU.upload(); // if you have a backend uploadUrl configured
//     },

    handleUploadComplete: function (oEvent) {
      MessageToast.show("Upload complete.");
    },

    handleTypeMissmatch: function (oEvent) {
      MessageToast.show("Invalid file type. Please upload .xls or .xlsx files.");
    }
  });
});