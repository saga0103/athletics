const ID = "1JayR-a4ESaVG64EAAE7W-lTrolkU-oh_Bb9O9u405Nw";

// ================== LOGIN ==================
function login(u,p){
  let sh = SpreadsheetApp.openById(ID).getSheetByName("USERS");
  let d = sh.getDataRange().getValues();

  for(let i=1;i<d.length;i++){
    if(d[i][0]==u && d[i][1]==p){
      return {status:true, role:d[i][2]};
    }
  }
  return {status:false};
}

// ================== TAMBAH ==================
function tambah(data){
  let sh = SpreadsheetApp.openById(ID).getSheetByName("PENDAFTARAN");

  let lorong = (sh.getLastRow()%8)+1;

  sh.appendRow([
    Date.now(),
    data.kod,
    data.nama,
    data.kategori,
    data.acara,
    lorong,
    "",
    data.rumah
  ]);
}

// ================== GET ==================
function getAll(){
  let sh = SpreadsheetApp.openById(ID).getSheetByName("PENDAFTARAN");
  let d = sh.getDataRange().getValues();
  d.shift();
  return d.sort((a,b)=>a[1].localeCompare(b[1]));
}

// ================== SAVE RESULT ==================
function saveResult(id,catatan){
  let ss = SpreadsheetApp.openById(ID);
  let sh = ss.getSheetByName("PENDAFTARAN");
  let d = sh.getDataRange().getValues();

  for(let i=1;i<d.length;i++){
    if(d[i][0]==id){
      sh.getRange(i+1,7).setValue(catatan);
    }
  }

  kiraRanking();
}

// ================== RANKING ==================
function kiraRanking(){
  let ss = SpreadsheetApp.openById(ID);
  let sh = ss.getSheetByName("PENDAFTARAN");
  let d = sh.getDataRange().getValues();

  let kumpulan = {};

  for(let i=1;i<d.length;i++){
    let kod = d[i][1];
    if(!kumpulan[kod]) kumpulan[kod]=[];
    if(d[i][6]!="") kumpulan[kod].push(d[i]);
  }

  let result = ss.getSheetByName("KEPUTUSAN");
  result.clear().appendRow(["ID","Kod","Nama","Catatan","Kedudukan","Mata"]);

  for(let kod in kumpulan){
    let arr = kumpulan[kod];

    arr.sort((a,b)=>parseFloat(a[6])-parseFloat(b[6]));

    arr.forEach((r,i)=>{
      let ked=i+1;
      let mata=[5,3,1][i]||0;

      result.appendRow([r[0],r[1],r[2],r[6],ked,mata]);
      updateMedal(r[7],ked,mata);
    });
  }
}

// ================== MEDAL ==================
function updateMedal(rumah,ked,mata){
  let sh = SpreadsheetApp.openById(ID).getSheetByName("MEDAL");
  let d = sh.getDataRange().getValues();

  for(let i=1;i<d.length;i++){
    if(d[i][0]==rumah){
      if(ked==1) sh.getRange(i+1,2).setValue(d[i][1]+1);
      if(ked==2) sh.getRange(i+1,3).setValue(d[i][2]+1);
      if(ked==3) sh.getRange(i+1,4).setValue(d[i][3]+1);

      sh.getRange(i+1,5).setValue(d[i][4]+mata);
    }
  }
}

////////////////////////////////////////////////////
// 📄 GENERATE PDF SETIAP ACARA
////////////////////////////////////////////////////
function generatePDFByAcara(kodAcara){

  let ss = SpreadsheetApp.openById(ID);
  let sh = ss.getSheetByName("KEPUTUSAN");
  let data = sh.getDataRange().getValues();

  let html = `
    <h2>KEPUTUSAN ACARA ${kodAcara}</h2>
    <table border="1" cellpadding="5">
      <tr>
        <th>Kedudukan</th>
        <th>Nama</th>
        <th>Catatan</th>
      </tr>
  `;

  data.forEach(r=>{
    if(r[1]==kodAcara){
      html+=`
        <tr>
          <td>${r[4]}</td>
          <td>${r[2]}</td>
          <td>${r[3]}</td>
        </tr>`;
    }
  });

  html += "</table>";

  let blob = HtmlService.createHtmlOutput(html)
    .getBlob()
    .getAs('application/pdf')
    .setName("Keputusan_"+kodAcara+".pdf");

  let file = DriveApp.createFile(blob);

  return file.getUrl();
}
