function ememtyPaletteApply(payloadJson){
  try{
    var data=eval('('+payloadJson+')');
    if(!app.documents.length) return 'Age ekta document khulo';
    var doc=app.activeDocument;
    var names=['Primary','Secondary','Accent'];
    var rgbColors=[];
    for(var i=0;i<data.colors.length;i++){
      var hex=data.colors[i].replace('#','');
      var c=new RGBColor();
      c.red=parseInt(hex.substring(0,2),16);
      c.green=parseInt(hex.substring(2,4),16);
      c.blue=parseInt(hex.substring(4,6),16);
      rgbColors.push(c);
      var swName=data.name+' '+names[i]+' '+data.colors[i];
      var exists=false;
      for(var s=0;s<doc.swatches.length;s++){ if(doc.swatches[s].name===swName){exists=true;break;} }
      if(!exists){ var sw=doc.swatches.add(); sw.name=swName; sw.color=c; }
    }
    var ab=doc.artboards.add([0,0,1080,-1350]);
    ab.name='Palette - '+data.name;
    var layer=doc.layers.add(); layer.name='Ememty Palette';
    var bg=layer.pathItems.rectangle(0,0,1080,1350);
    bg.filled=true; bg.fillColor=rgbColors[1]; bg.stroked=false;
    var title=layer.textFrames.add();
    title.contents=data.name.toUpperCase();
    title.position=[80,-110];
    title.textRange.characterAttributes.size=44;
    title.textRange.characterAttributes.fillColor=rgbColors[0];
    var roles=['PRIMARY 60%','SECONDARY 30%','ACCENT 10%'];
    for(var j=0;j<3;j++){
      var y=-220-(j*330);
      var rect=layer.pathItems.rectangle(y,80,920,240);
      rect.filled=true; rect.fillColor=rgbColors[j]; rect.stroked=false;
      var hex=data.colors[j].replace('#','');
      var r=parseInt(hex.substring(0,2),16),g=parseInt(hex.substring(2,4),16),b=parseInt(hex.substring(4,6),16);
      var k=1-Math.max(r,g,b)/255;
      var cm=[0,0,0,100];
      if(k<1){ cm=[Math.round((1-r/255-k)/(1-k)*100),Math.round((1-g/255-k)/(1-k)*100),Math.round((1-b/255-k)/(1-k)*100),Math.round(k*100)]; }
      var tf=layer.textFrames.add();
      tf.contents=roles[j]+'\r'+data.colors[j]+'\rRGB '+r+' '+g+' '+b+'\rCMYK '+cm.join(' ');
      tf.position=[110,y-50];
      tf.textRange.characterAttributes.size=30;
      tf.textRange.characterAttributes.fillColor=(j===1)?rgbColors[0]:rgbColors[1];
    }
    return 'Swatch + palette board ready';
  }catch(e){ return 'Error: '+e.message; }
}
