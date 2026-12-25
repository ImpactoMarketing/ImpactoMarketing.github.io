package br.com.iltalk.office;

import android.app.*;
import android.os.Bundle;
import android.os.CancellationSignal;
import android.os.ParcelFileDescriptor;
import android.content.*;
import android.net.Uri;
import android.print.*;
import android.webkit.*;
import android.util.Base64;
import android.widget.Toast;
import android.widget.EditText;
import java.io.*;
import java.util.HashSet;
import java.util.Arrays;
import org.json.JSONObject;
import androidx.webkit.WebViewCompat;
import androidx.webkit.WebViewFeature;

public class MainActivity extends Activity {
 private WebView web;
 private ValueCallback<Uri[]> chooser;
 private byte[] pending;
 private static final String HOST="appassets.androidplatform.net";
 private static final int OPEN=10,SAVE=11;
 private static final String SITE="marketing.il-talk.com.br";
 private String nativeScript="";
 private boolean trusted(Uri u){return "https".equals(u.getScheme())&&(u.getPort()==-1||u.getPort()==443)&&(HOST.equals(u.getHost())||SITE.equals(u.getHost()));}
 private void openExternal(Uri u){String scheme=u.getScheme();if(!Arrays.asList("https","http","mailto","tel").contains(scheme))return;try{startActivity(new Intent(Intent.ACTION_VIEW,u));}catch(Exception e){message("Não foi possível abrir o link.");}}
 private String assetText(String name)throws IOException{try(InputStream in=getAssets().open(name);ByteArrayOutputStream out=new ByteArrayOutputStream()){byte[] b=new byte[8192];int n;while((n=in.read(b))!=-1)out.write(b,0,n);return out.toString("UTF-8");}}
 private void localFallback(Uri u){String path=u.getEncodedPath();if(path==null||path.isEmpty())path="/office/";web.loadUrl("https://"+HOST+path+(u.getEncodedQuery()==null?"":"?"+u.getEncodedQuery())+(u.getEncodedFragment()==null?"":"#"+u.getEncodedFragment()));message("Sem ligação ao site. A usar a cópia incluída; serviços online precisam de internet.");}
 private void message(String text){runOnUiThread(()->Toast.makeText(this,text,Toast.LENGTH_LONG).show());}
 @Override public void onCreate(Bundle state){super.onCreate(state);web=new WebView(this);setContentView(web);
  web.setOnApplyWindowInsetsListener((v,insets)->{v.setPadding(insets.getSystemWindowInsetLeft(),insets.getSystemWindowInsetTop(),insets.getSystemWindowInsetRight(),insets.getSystemWindowInsetBottom());return insets;});
  WebSettings s=web.getSettings();s.setJavaScriptEnabled(true);s.setDomStorageEnabled(true);s.setAllowFileAccess(false);s.setAllowContentAccess(true);s.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
  s.setSupportMultipleWindows(true);
  try{nativeScript=assetText("office/native.js");}catch(IOException e){message("Não foi possível preparar a gravação nativa.");}
  if(WebViewFeature.isFeatureSupported(WebViewFeature.WEB_MESSAGE_LISTENER)){
   WebViewCompat.addWebMessageListener(web,"ILNativeTransport",new HashSet<>(Arrays.asList("https://"+SITE,"https://"+HOST)),(view,msg,origin,main,reply)->{
    if(!main||!trusted(origin))return;
    try{JSONObject data=new JSONObject(msg.getData());String action=data.optString("action");FilesBridge bridge=new FilesBridge();if("save".equals(action))bridge.save(data.getString("data"),data.getString("name"),data.optString("mime"));else if("print".equals(action))bridge.print();}catch(Exception e){message("Não foi possível preparar o ficheiro.");}
   });
   if(WebViewFeature.isFeatureSupported(WebViewFeature.DOCUMENT_START_SCRIPT))WebViewCompat.addDocumentStartJavaScript(web,nativeScript,new HashSet<>(Arrays.asList("https://"+SITE,"https://"+HOST)));
  }else message("Atualize o Android System WebView para guardar ficheiros pelo aplicativo.");
  web.setDownloadListener((url,agent,disposition,mime,length)->openExternal(Uri.parse(url)));
  web.setWebViewClient(new WebViewClient(){
   @Override public WebResourceResponse shouldInterceptRequest(WebView v,WebResourceRequest r){Uri u=r.getUrl();if(!HOST.equals(u.getHost())||!"https".equals(u.getScheme()))return null;
    try{String path=u.getPath();if(path==null||path.contains("..")||path.contains("\\"))throw new IOException();if(path.endsWith("/"))path+="index.html";String file=path.substring(1);String ext=MimeTypeMap.getFileExtensionFromUrl(file),mime=MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext);if(file.endsWith(".js"))mime="application/javascript";return new WebResourceResponse(mime==null?"application/octet-stream":mime,"UTF-8",getAssets().open(file));}catch(Exception e){return new WebResourceResponse("text/plain","UTF-8",404,"Not Found",null,new ByteArrayInputStream(new byte[0]));}}
   @Override public boolean shouldOverrideUrlLoading(WebView v,WebResourceRequest r){Uri u=r.getUrl();if(trusted(u))return false;if(!r.isForMainFrame())return false;openExternal(u);return true;}
   @Override public void onPageFinished(WebView v,String url){if(trusted(Uri.parse(url)))v.evaluateJavascript(nativeScript,null);}
   @Override public void onReceivedError(WebView v,WebResourceRequest request,WebResourceError error){if(request.isForMainFrame()&&SITE.equals(request.getUrl().getHost()))localFallback(request.getUrl());}
   @Override public void onReceivedHttpError(WebView v,WebResourceRequest request,WebResourceResponse response){if(request.isForMainFrame()&&SITE.equals(request.getUrl().getHost())&&response.getStatusCode()>=500)localFallback(request.getUrl());}
  });
  web.setWebChromeClient(new WebChromeClient(){
   @Override public boolean onCreateWindow(WebView view,boolean dialog,boolean gesture,android.os.Message result){
    if(!gesture)return false;WebView popup=new WebView(MainActivity.this);popup.setWebViewClient(new WebViewClient(){@Override public boolean shouldOverrideUrlLoading(WebView v,WebResourceRequest request){Uri u=request.getUrl();if(trusted(u))web.loadUrl(u.toString());else openExternal(u);popup.destroy();return true;}});((WebView.WebViewTransport)result.obj).setWebView(popup);result.sendToTarget();return true;
   }
   @Override public boolean onShowFileChooser(WebView v,ValueCallback<Uri[]> c,FileChooserParams p){if(chooser!=null)chooser.onReceiveValue(null);chooser=c;try{startActivityForResult(p.createIntent(),OPEN);}catch(Exception e){chooser.onReceiveValue(null);chooser=null;message("Não foi possível abrir o seletor.");}return true;}
   @Override public boolean onJsPrompt(WebView v,String url,String msg,String value,JsPromptResult result){EditText input=new EditText(MainActivity.this);input.setSingleLine(true);input.setText(value);new AlertDialog.Builder(MainActivity.this).setMessage(msg).setView(input).setPositiveButton("Guardar",(a,b)->result.confirm(input.getText().toString())).setNegativeButton("Cancelar",(a,b)->result.cancel()).setOnCancelListener(a->result.cancel()).show();return true;}
   @Override public boolean onJsAlert(WebView v,String url,String msg,JsResult result){new AlertDialog.Builder(MainActivity.this).setMessage(msg).setPositiveButton("OK",(a,b)->result.confirm()).setOnCancelListener(a->result.cancel()).show();return true;}
   @Override public boolean onJsBeforeUnload(WebView v,String url,String msg,JsResult result){new AlertDialog.Builder(MainActivity.this).setMessage("Guarde os ficheiros antes de mudar de página. Quer continuar?").setPositiveButton("Continuar",(a,b)->result.confirm()).setNegativeButton("Ficar nesta página",(a,b)->result.cancel()).setOnCancelListener(a->result.cancel()).show();return true;}
   @Override public boolean onJsConfirm(WebView v,String url,String msg,JsResult result){new AlertDialog.Builder(MainActivity.this).setMessage(msg).setPositiveButton("Continuar",(a,b)->result.confirm()).setNegativeButton("Cancelar",(a,b)->result.cancel()).setOnCancelListener(a->result.cancel()).show();return true;}
  });
  if(state==null||web.restoreState(state)==null)web.loadUrl("https://"+SITE+"/office/");
 }
 public class FilesBridge {
  public void save(String data,String name,String mime){
   if(data.length()>42000000){message("Use um ficheiro até 30 MB.");return;}
   try{final byte[] bytes=Base64.decode(data,Base64.DEFAULT);runOnUiThread(()->{if(pending!=null){message("Conclua primeiro a gravação anterior.");return;}pending=bytes;Intent i=new Intent(Intent.ACTION_CREATE_DOCUMENT).addCategory(Intent.CATEGORY_OPENABLE).setType(mime==null||mime.isEmpty()?"application/octet-stream":mime);i.putExtra(Intent.EXTRA_TITLE,name.replaceAll("[\\\\/:*?\"<>|]","-"));try{startActivityForResult(i,SAVE);}catch(Exception e){pending=null;message("Não foi possível guardar.");}});}catch(Exception e){message("Não foi possível preparar o ficheiro.");}
  }
  public void print(){runOnUiThread(()->{PrintManager pm=(PrintManager)getSystemService(PRINT_SERVICE);PrintDocumentAdapter inner=web.createPrintDocumentAdapter("IL Office");
    PrintDocumentAdapter adapter=new PrintDocumentAdapter(){
      @Override public void onStart(){inner.onStart();}
      @Override public void onLayout(PrintAttributes oldA,PrintAttributes newA,CancellationSignal cancel,LayoutResultCallback callback,Bundle extras){inner.onLayout(oldA,newA,cancel,callback,extras);}
      @Override public void onWrite(PageRange[] pages,ParcelFileDescriptor destination,CancellationSignal cancel,WriteResultCallback callback){inner.onWrite(pages,destination,cancel,callback);}
      @Override public void onFinish(){inner.onFinish();web.evaluateJavascript("window.dispatchEvent(new Event('afterprint'))",null);}
    };
    pm.print("IL Office",adapter,new PrintAttributes.Builder().build());});}
 }
 @Override protected void onActivityResult(int request,int result,Intent data){super.onActivityResult(request,result,data);
  if(request==OPEN&&chooser!=null){chooser.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(result,data));chooser=null;}
  if(request==SAVE){byte[] bytes=pending;pending=null;if(result==RESULT_OK&&data!=null&&data.getData()!=null&&bytes!=null){Uri uri=data.getData();new Thread(()->{try(OutputStream out=getContentResolver().openOutputStream(uri)){if(out==null)throw new IOException();out.write(bytes);message("Ficheiro guardado.");}catch(Exception e){message("Erro ao guardar. Tente novamente.");}}).start();}}
 }
 @Override public void onSaveInstanceState(Bundle state){super.onSaveInstanceState(state);web.saveState(state);}
 @Override public void onBackPressed(){if(web.canGoBack()){web.goBack();return;}new AlertDialog.Builder(this).setMessage("Guarde os seus documentos e planilhas antes de sair.").setPositiveButton("Sair",(a,b)->finish()).setNegativeButton("Continuar a trabalhar",null).show();}
 @Override protected void onDestroy(){if(chooser!=null)chooser.onReceiveValue(null);web.destroy();super.onDestroy();}
}
