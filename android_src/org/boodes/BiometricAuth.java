package org.boodes;

import android.app.Activity;
import android.hardware.biometrics.BiometricPrompt;
import android.content.DialogInterface;
import android.os.Build;
import android.os.CancellationSignal;
import java.util.concurrent.Executor;

public final class BiometricAuth {
    private BiometricAuth() {}

    public interface Callback {
        void onSuccess();
        void onError(int code, String message);
        void onFailed();
    }

    public static void authenticate(final Activity activity, final Callback callback) {
        if (Build.VERSION.SDK_INT < 28) {
            callback.onError(-1, "BiometricPrompt requires Android 9 or newer");
            return;
        }

        final Executor executor = activity.getMainExecutor();

        BiometricPrompt prompt = new BiometricPrompt.Builder(activity)
                .setTitle("فتح Boodes")
                .setSubtitle("تحقق من هويتك باستخدام البصمة")
                .setDescription("يمكنك إلغاء العملية واستخدام كلمة المرور")
                .setNegativeButton("استخدام كلمة المرور", executor,
                        new DialogInterface.OnClickListener() {
                            @Override
                            public void onClick(DialogInterface dialog, int which) {
                                callback.onError(13, "Password selected");
                            }
                        })
                .build();

        prompt.authenticate(new CancellationSignal(), executor,
                new BiometricPrompt.AuthenticationCallback() {
                    @Override
                    public void onAuthenticationSucceeded(
                            BiometricPrompt.AuthenticationResult result) {
                        callback.onSuccess();
                    }

                    @Override
                    public void onAuthenticationFailed() {
                        callback.onFailed();
                    }

                    @Override
                    public void onAuthenticationError(
                            int errorCode, CharSequence errString) {
                        callback.onError(
                                errorCode,
                                errString == null ? "" : errString.toString()
                        );
                    }
                });
    }
}
