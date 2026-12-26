// Téléchargement du document affiché en PDF ou en Word, entièrement dans le navigateur.
// S, D, montant, totaux, fmt et enLettres viennent du script de index.html.
const COULEUR='0b5cad',GRIS='c5d0dc';
const libs={};
const charger=src=>libs[src]||=new Promise((ok,ko)=>{
  const s=document.createElement('script');
  s.src=src;s.onload=ok;
  s.onerror=()=>{delete libs[src];s.remove();ko(new Error('Chargement impossible : '+src))};
  document.head.append(s);
});

function contenu(){
  const d=D(),pro=S.t=='pro',x=totaux();
  const nb=(v,min=0)=>(+v||0).toLocaleString('fr-FR',{minimumFractionDigits:min,maximumFractionDigits:6});
  const remplies=d.l.filter(l=>l.d.trim()||+l.p);
  return{
    titre:pro?'Facture proforma':'Bon de commande',
    tiers:pro?'Client':'Fournisseur',
    signature:pro?'Bon pour accord (client)':'Accusé du fournisseur',
    num:d.num,date:d.date.split('-').reverse().join('/'),
    soc:S.soc,socinfo:S.socinfo.trim(),cli:d.cli,cliinfo:d.cliinfo.trim(),cond:d.cond.trim(),
    lignes:(remplies.length?remplies:d.l).map(l=>[l.d,nb(l.q),nb(l.p,2),fmt(montant(l))]),
    totaux:[
      ['Total HT',fmt(x.ht)],
      ...(x.rem?[['Remise ('+nb(x.rem)+' %)','- '+fmt(x.ht-x.net)],['Net HT',fmt(x.net)]]:[]),
      ['TVA ('+d.tva+' %)',fmt(x.tva)],
      ['Total TTC',fmt(x.ttc)]
    ],
    lettres:enLettres(x.ttc)
  };
}

async function versPDF(c){
  await charger('vendor/pdf.js');
  const{jsPDF,autoTable,fonts}=PDFLIB,M=14,L=210-2*M;
  const pdf=new jsPDF({unit:'mm',format:'a4',compress:true});
  for(const style of['normal','bold']){
    pdf.addFileToVFS(`DejaVu-${style}.ttf`,fonts[style]);
    pdf.addFont(`DejaVu-${style}.ttf`,'DejaVu',style);
  }
  // jsPDF ne remet l'arabe de droite à gauche que si on le lui demande
  const ecrire=pdf.text;
  pdf.text=function(t,x,y,o,...r){
    if(/[\u0590-\u08ff]/.test(t))o={...o,isInputVisual:false,isOutputVisual:true,isInputRtl:false,isOutputRtl:false,isSymmetricSwapping:true};
    return ecrire.call(this,t,x,y,o,...r);
  };
  pdf.setProperties({title:`${c.titre} ${c.num}`,author:c.soc});
  let y=M;
  const table=o=>{
    autoTable(pdf,{startY:y,theme:'plain',margin:M,...o,
      styles:{font:'DejaVu',fontSize:9,textColor:'#16263a',cellPadding:1,overflow:'linebreak',...o.styles}});
    y=pdf.lastAutoTable.finalY;
  };
  const demi={0:{cellWidth:L/2},1:{cellWidth:L/2}},gras={fontStyle:'bold'};
  pdf.setFillColor('#'+COULEUR);pdf.rect(M,y,L,1.5,'F');y+=5;
  table({columnStyles:demi,body:[
    [{content:c.soc,styles:{...gras,fontSize:13}},{content:c.titre,styles:{...gras,fontSize:16,textColor:'#'+COULEUR}}],
    [c.socinfo,`N° ${c.num}\nDate : ${c.date}`]
  ]});
  y+=6;
  table({columnStyles:demi,body:[
    [{content:c.tiers,styles:{...gras,textColor:'#'+COULEUR}},{content:c.cond?'Conditions':'',styles:{...gras,textColor:'#'+COULEUR}}],
    [{content:c.cli,styles:gras},{content:c.cond,rowSpan:2}],
    [c.cliinfo]
  ]});
  y+=6;
  const droite={halign:'right'};
  table({
    head:[['Désignation',...['Qté','Prix U. HT','Montant HT'].map(content=>({content,styles:droite}))]],
    body:c.lignes,rowPageBreak:'avoid',
    headStyles:{fillColor:'#'+COULEUR,textColor:'#ffffff'},
    bodyStyles:{lineColor:'#'+GRIS,lineWidth:{bottom:.2}},
    styles:{cellPadding:1.8},
    columnStyles:{1:{...droite,cellWidth:20},2:{...droite,cellWidth:34},3:{...droite,cellWidth:42}}
  });
  y+=4;
  table({
    pageBreak:'avoid',margin:{top:M,bottom:M,right:M,left:210-M-90},
    columnStyles:{0:{cellWidth:38},1:{...droite,cellWidth:52}},
    body:c.totaux.map((l,i)=>i<c.totaux.length-1?l:l.map(content=>({content,
      styles:{...gras,fontSize:11,cellPadding:{top:2,bottom:1,left:1,right:1},lineColor:'#'+COULEUR,lineWidth:{top:.5}}})))
  });
  y+=6;
  table({pageBreak:'avoid',body:[['Arrêté le présent document à la somme de :'],[{content:c.lettres,styles:gras}]]});
  y+=8;
  table({pageBreak:'avoid',columnStyles:demi,body:[
    [{content:'Cachet et signature',styles:{minCellHeight:28}},{content:c.signature,styles:droite}]
  ]});
  const pages=pdf.getNumberOfPages();
  if(pages>1)for(let p=1;p<=pages;p++){
    pdf.setPage(p);pdf.setFont('DejaVu','normal');pdf.setFontSize(8);pdf.setTextColor('#5b6b7d');
    pdf.text(`${p} / ${pages}`,210-M,291,{align:'right'});
  }
  return pdf.output('blob');
}

async function versWord(c){
  await charger('vendor/word.js');
  const{Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle,TableLayoutType}=WORDLIB;
  const L=10318,rien={style:BorderStyle.NONE,size:0,color:'auto'}; // largeur utile A4 en twips
  const sansBord={top:rien,bottom:rien,left:rien,right:rien};
  const trait=(color,size)=>({style:BorderStyle.SINGLE,size,color});
  // Chaque retour à la ligne de la saisie devient un paragraphe
  const texte=(t,run={},par={})=>String(t).split('\n').map(text=>new Paragraph({...par,children:[new TextRun({text,...run})]}));
  const cellule=(children,width,o={})=>new TableCell({children,width:{size:width,type:WidthType.DXA},borders:sansBord,
    margins:{top:50,bottom:50,left:80,right:80},...o});
  const tableau=(columnWidths,rows,o={})=>new Table({columnWidths,rows,layout:TableLayoutType.FIXED,
    width:{size:columnWidths.reduce((a,b)=>a+b),type:WidthType.DXA},
    borders:{...sansBord,insideHorizontal:rien,insideVertical:rien},...o});
  const ligne=(children,o={})=>new TableRow({children,cantSplit:true,...o});
  const espace=(after=160)=>new Paragraph({spacing:{after},children:[]});
  const droite={alignment:AlignmentType.RIGHT},bleu={bold:true,color:COULEUR},demi=[L/2,L/2];
  const barre={borders:{...sansBord,top:trait(COULEUR,36)},margins:{top:160,bottom:50,left:80,right:80}};
  const W=[4918,1100,1950,2350],T=[2300,2900];
  const children=[
    tableau(demi,[ligne([
      cellule([...texte(c.soc,{bold:true,size:28}),...texte(c.socinfo)],L/2,barre),
      cellule([...texte(c.titre,{...bleu,size:34}),...texte(`N° ${c.num}\nDate : ${c.date}`)],L/2,barre)
    ])]),
    espace(),
    tableau(demi,[ligne([
      cellule([...texte(c.tiers,bleu),...texte(c.cli,{bold:true}),...texte(c.cliinfo)],L/2),
      cellule(c.cond?[...texte('Conditions',bleu),...texte(c.cond)]:texte(''),L/2)
    ])]),
    espace(),
    tableau(W,[
      ligne(['Désignation','Qté','Prix U. HT','Montant HT'].map((t,i)=>
        cellule(texte(t,{bold:true,color:'FFFFFF'},i?droite:{}),W[i],{shading:{fill:COULEUR}})),{tableHeader:true}),
      ...c.lignes.map(l=>ligne(l.map((t,i)=>
        cellule(texte(t,{},i?droite:{}),W[i],{borders:{...sansBord,bottom:trait(GRIS,4)}}))))
    ]),
    espace(),
    tableau(T,c.totaux.map((l,n)=>{
      const fin=n==c.totaux.length-1;
      return ligne(l.map((t,i)=>cellule(texte(t,fin?{bold:true,size:24}:{},{...(i?droite:{}),keepNext:true}),T[i],
        fin?{borders:{...sansBord,top:trait(COULEUR,12)}}:{})));
    }),droite),
    espace(),
    new Paragraph({keepLines:true,spacing:{after:400},children:[
      new TextRun('Arrêté le présent document à la somme de : '),new TextRun({text:c.lettres,bold:true})]}),
    tableau(demi,[ligne([cellule(texte('Cachet et signature'),L/2),cellule(texte(c.signature,{},droite),L/2)],
      {height:{value:1600,rule:'atLeast'}})])
  ];
  return Packer.toBlob(new Document({
    title:`${c.titre} ${c.num}`,creator:c.soc||'FACTEURA',
    styles:{default:{document:{run:{font:'Calibri',size:21,language:{value:'fr-FR'}}}}},
    sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:794,bottom:794,left:794,right:794}}},children}]
  }));
}

async function telecharger(format){
  const etat=$('#dletat'),boutons=document.querySelectorAll('[data-dl]');
  boutons.forEach(b=>b.disabled=true);etat.textContent='Préparation du fichier…';
  try{
    const c=contenu(),blob=await(format=='pdf'?versPDF:versWord)(c);
    const a=document.createElement('a');
    a.href=URL.createObjectURL(blob);
    a.download=`${c.titre} ${c.num}`.trim().replace(/[\\/:*?"<>|\s]+/g,'-')+'.'+format;
    document.body.append(a);a.click();a.remove();
    setTimeout(()=>URL.revokeObjectURL(a.href),60000);
    etat.textContent='Fichier créé : '+a.download;
  }catch(e){
    console.error(e);
    etat.textContent='Le fichier n’a pas pu être créé. Vérifiez votre connexion, puis réessayez.';
  }finally{boutons.forEach(b=>b.disabled=false)}
}
