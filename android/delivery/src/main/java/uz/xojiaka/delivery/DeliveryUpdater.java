package uz.xojiaka.delivery;

import android.app.*;
import android.content.*;
import android.net.Uri;
import android.os.*;
import android.provider.Settings;
import android.widget.Toast;
import org.json.JSONObject;
import java.net.*;
import java.io.*;

public final class DeliveryUpdater {
    private DeliveryUpdater() {}
    public static void check(Activity a) {
        new Thread(() -> {
            HttpURLConnection c = null;
            try {
                c = (HttpURLConnection)new URL("https://xojiaka.pythonanywhere.com/delivery/api/version").openConnection();
                c.setConnectTimeout(20000); c.setReadTimeout(20000);
                c.setInstanceFollowRedirects(false);
                if(c.getResponseCode()!=200) throw new IOException();
                ByteArrayOutputStream out = new ByteArrayOutputStream();
                try(InputStream in=c.getInputStream()) { byte[] b=new byte[4096]; int n; while((n=in.read(b))!=-1){out.write(b,0,n); if(out.size()>65536)throw new IOException();} }
                JSONObject j=new JSONObject(out.toString("UTF-8"));
                int current=a.getPackageManager().getPackageInfo(a.getPackageName(),0).versionCode;
                int version=j.optInt("version_code",0);
                String url=j.optString("url");
                a.runOnUiThread(()->{
                    if(a.isFinishing()||a.isDestroyed())return;
                    if(version<=current){Toast.makeText(a,"Yangi versiya yo‘q",Toast.LENGTH_SHORT).show();return;}
                    if(!url.matches("https://github\\.com/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+/releases/download/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+\\.apk")){Toast.makeText(a,"APK manzili noto‘g‘ri",Toast.LENGTH_LONG).show();return;}
                    new AlertDialog.Builder(a).setTitle("Yangi versiya: "+j.optString("version_name"))
                        .setMessage(j.optString("notes")).setNegativeButton("Keyin",null)
                        .setPositiveButton("Yuklash",(d,w)->download(a,url)).show();
                });
            } catch(Exception e){a.runOnUiThread(()->Toast.makeText(a,"Versiyani tekshirib bo‘lmadi",Toast.LENGTH_LONG).show());}
            finally {if(c!=null)c.disconnect();}
        }).start();
    }
    private static void download(Activity a,String url){
        try {
            if(Build.VERSION.SDK_INT>=26&&!a.getPackageManager().canRequestPackageInstalls()){
                a.startActivity(new Intent(Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES,Uri.parse("package:"+a.getPackageName())));
                Toast.makeText(a,"Ruxsat bering, keyin yangilashni qayta bosing",Toast.LENGTH_LONG).show();return;
            }
            DownloadManager dm=(DownloadManager)a.getSystemService(Context.DOWNLOAD_SERVICE);
            DownloadManager.Request r=new DownloadManager.Request(Uri.parse(url));
            r.setTitle("Xoji Aka Delivery").setMimeType("application/vnd.android.package-archive").setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
            r.setDestinationInExternalFilesDir(a,Environment.DIRECTORY_DOWNLOADS,"delivery-"+System.currentTimeMillis()+".apk");
            long id=dm.enqueue(r);
            a.getSharedPreferences("delivery_update",0).edit().putLong("download",id).apply();
            Toast.makeText(a,"Yuklanmoqda. Tugagach Profil orqali o‘rnating",Toast.LENGTH_LONG).show();
        }catch(Exception e){Toast.makeText(a,"Yuklash boshlanmadi",Toast.LENGTH_LONG).show();}
    }
    public static void install(Activity a){
        try{
            long id=a.getSharedPreferences("delivery_update",0).getLong("download",-1);
            DownloadManager dm=(DownloadManager)a.getSystemService(Context.DOWNLOAD_SERVICE);
            Uri uri=dm.getUriForDownloadedFile(id);
            if(uri==null){Toast.makeText(a,"APK hali yuklanmagan",Toast.LENGTH_SHORT).show();return;}
            Intent i=new Intent(Intent.ACTION_VIEW).setDataAndType(uri,"application/vnd.android.package-archive").addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            a.startActivity(i);
        }catch(Exception e){Toast.makeText(a,"O‘rnatishni boshlash imkoni bo‘lmadi",Toast.LENGTH_LONG).show();}
    }
}
