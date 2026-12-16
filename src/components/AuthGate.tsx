import React from 'react';
import { signInWithPopup, signOut } from 'firebase/auth';
import { AlertCircle, Clock, LogIn, LogOut, RefreshCw, ShieldCheck, Wrench } from 'lucide-react';
import { auth, googleProvider, isFirebaseConfigured } from '../lib/firebase';
import type { UserProfile } from '../types/inventory';
import { PWAInstallButton } from './PWAInstallButton';

interface AuthGateProps {
  authReady: boolean;
  firebaseOffline: boolean;
  userEmail: string | null;
  emailVerified: boolean;
  profile: UserProfile | null;
  authError: string | null;
  onRetryProfile: () => void;
}

export const AuthGate: React.FC<AuthGateProps> = ({
  authReady,
  firebaseOffline,
  userEmail,
  emailVerified,
  profile,
  authError,
  onRetryProfile,
}) => {
  const [signingIn, setSigningIn] = React.useState(false);
  const [loginError, setLoginError] = React.useState<string | null>(null);

  if (!isFirebaseConfigured) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <div className="max-w-xl w-full bg-white border border-slate-200 rounded-2xl p-6 sm:p-8 shadow-sm">
          <div className="flex items-center gap-3 mb-4">
            <div className="w-11 h-11 rounded-xl bg-blue-700 text-white flex items-center justify-center">
              <Wrench className="w-5 h-5" />
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-900">Manual Inventory</h1>
              <p className="text-sm text-slate-500">Firebase Configuration Required</p>
            </div>
          </div>
          <p className="text-sm text-slate-600 leading-relaxed mb-4">
            Firebase credentials are not configured yet in <code className="bg-slate-100 px-1.5 py-0.5 rounded text-slate-800">firebase-applet-config.json</code>.
            This application requires Firebase Firestore and Firebase Authentication for permanent site store storage.
          </p>
          <ol className="list-decimal list-inside space-y-2 text-sm text-slate-700 bg-slate-50 border border-slate-200 rounded-xl p-4">
            <li>Create a Firebase project and enable <strong>Cloud Firestore</strong> and <strong>Google Authentication</strong>.</li>
            <li>Register a Web App in Firebase Console and copy the config into <code className="bg-white px-1 py-0.5 rounded border border-slate-200">firebase-applet-config.json</code>.</li>
            <li>Deploy <code className="bg-white px-1 py-0.5 rounded border border-slate-200">firestore.rules</code> to enforce role-based access and atomic stock transactions.</li>
          </ol>
        </div>
      </div>
    );
  }

  if (!authReady) {
    return (
      <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center p-6">
        <div className="w-14 h-14 rounded-2xl bg-blue-700 flex items-center justify-center shadow-sm mb-4">
          <img src={`${import.meta.env.BASE_URL}icon.svg`} alt="Manual Inventory" className="w-10 h-10" />
        </div>
        <h1 className="text-lg font-bold text-slate-900">Manual Inventory</h1>
        <p className="text-sm text-slate-500 mt-1">Connecting to Diesel Management database...</p>
      </div>
    );
  }

  if (userEmail && !emailVerified) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <div className="max-w-md w-full bg-white border border-slate-200 rounded-2xl p-6 shadow-sm text-center">
          <AlertCircle className="w-10 h-10 text-amber-600 mx-auto mb-3" />
          <h2 className="text-lg font-semibold text-slate-900">
            Email Verification Required
          </h2>
          <p className="text-sm text-slate-600 mt-2 leading-relaxed">
            Your signed-in account <strong>{userEmail}</strong> must have a verified email address before store access can be evaluated.
          </p>
          <div className="mt-5 flex justify-center">
            <button
              type="button"
              onClick={() => signOut(auth)}
              className="min-h-[42px] inline-flex items-center justify-center gap-2 px-4 py-2 rounded-lg bg-slate-900 text-white text-sm font-medium hover:bg-slate-800 transition-colors"
            >
              <LogOut className="w-4 h-4" />
              Sign Out
            </button>
          </div>
        </div>
      </div>
    );
  }

  if (
    userEmail &&
    profile &&
    (profile.role === 'pending' ||
      !profile.active ||
      profile.status === 'rejected' ||
      profile.status === 'inactive' ||
      profile.status === 'pending')
  ) {
    const isRejected = profile.status === 'rejected';
    const isPending =
      !isRejected &&
      profile.status !== 'inactive' &&
      (profile.role === 'pending' || profile.status === 'pending');
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <div className="max-w-md w-full bg-white border border-slate-200 rounded-2xl p-6 shadow-sm text-center">
          {isPending ? (
            <Clock className="w-10 h-10 text-amber-600 mx-auto mb-3" />
          ) : (
            <AlertCircle className="w-10 h-10 text-red-600 mx-auto mb-3" />
          )}
          <h2 className="text-lg font-semibold text-slate-900">
            {isPending
              ? 'Pending Master Admin Approval'
              : isRejected
                ? 'Access Request Rejected'
                : 'Account Deactivated'}
          </h2>
          <p className="text-sm text-slate-600 mt-2 leading-relaxed">
            {isPending ? (
              <>
                Your account <strong>{userEmail}</strong> is registered with status{' '}
                <strong>Pending</strong> and has zero access to inventory data until approved and assigned a role by the Master Admin.
              </>
            ) : isRejected ? (
              <>
                Your access request for <strong>{userEmail}</strong> was rejected by the Master Admin. All inventory records remain restricted.
              </>
            ) : (
              <>
                Your access for <strong>{userEmail}</strong> has been deactivated by the Master Admin. All inventory records remain restricted.
              </>
            )}
          </p>
          <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
            {isPending && (
              <button
                type="button"
                onClick={onRetryProfile}
                className="min-h-[42px] inline-flex items-center justify-center gap-2 px-4 py-2 rounded-lg bg-blue-700 text-white text-sm font-medium hover:bg-blue-800 transition-colors"
              >
                <RefreshCw className="w-4 h-4" />
                Check Approval Status
              </button>
            )}
            <button
              type="button"
              onClick={() => signOut(auth)}
              className="min-h-[42px] inline-flex items-center justify-center gap-2 px-4 py-2 rounded-lg bg-slate-900 text-white text-sm font-medium hover:bg-slate-800 transition-colors"
            >
              <LogOut className="w-4 h-4" />
              Sign Out
            </button>
          </div>
        </div>
      </div>
    );
  }

  const handleGoogleSignIn = async () => {
    setSigningIn(true);
    setLoginError(null);
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      setLoginError(err instanceof Error ? err.message : 'Sign-in was cancelled or failed.');
    } finally {
      setSigningIn(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col justify-center items-center p-4 sm:p-6">
      <div className="max-w-md w-full bg-white border border-slate-200 rounded-2xl p-6 sm:p-8 shadow-sm">
        <div className="flex items-center justify-between gap-3 mb-6">
          <div className="flex items-center gap-3">
            <img src={`${import.meta.env.BASE_URL}icon.svg`} alt="Manual Inventory" className="w-11 h-11 rounded-xl shrink-0" />
            <div>
              <h1 className="text-xl font-bold text-slate-900">Manual Inventory</h1>
              <p className="text-xs text-slate-500">Diesel Management System</p>
            </div>
          </div>
          <PWAInstallButton compact />
        </div>

        <div className="border-t border-slate-100 pt-5">
          <h2 className="text-base font-semibold text-slate-900">Sign in to Diesel Store</h2>
          <p className="text-sm text-slate-600 mt-1.5 leading-relaxed">
            Manage diesel receipts, equipment issues, equipment-vehicle mapping, 3-sheet Excel uploads, and diesel reports.
          </p>

          {(loginError || authError) && (
            <div className="mt-4 rounded-lg border border-red-200 bg-red-50 p-3 text-sm text-red-800 flex items-start gap-2.5">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-red-600" />
              <div className="flex-1">
                <p>{loginError || authError}</p>
                {authError && (
                  <button
                    type="button"
                    onClick={onRetryProfile}
                    className="mt-2 text-xs font-semibold text-red-900 underline"
                  >
                    Retry connection
                  </button>
                )}
              </div>
            </div>
          )}

          {firebaseOffline && (
            <div className="mt-4 rounded-lg border border-amber-200 bg-amber-50 p-3 text-xs text-amber-800">
              Firestore reported offline status. Verify your network connection before signing in.
            </div>
          )}

          <button
            type="button"
            disabled={signingIn}
            onClick={handleGoogleSignIn}
            className="mt-5 w-full min-h-[48px] inline-flex items-center justify-center gap-2.5 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-white text-sm font-semibold transition-colors shadow-xs"
          >
            <LogIn className="w-4 h-4" />
            <span>{signingIn ? 'Signing in...' : 'Sign in with Google'}</span>
          </button>

          <div className="mt-6 pt-5 border-t border-slate-100 space-y-2.5 text-xs text-slate-500">
            <div className="flex items-start gap-2">
              <ShieldCheck className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />
              <span>
                <strong className="text-slate-700">Approval &amp; Role Access:</strong> New sign-ins require Administrator approval before store access is unlocked. Roles include Master Admin, Administrator, Store Operator, and View Only.
              </span>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
