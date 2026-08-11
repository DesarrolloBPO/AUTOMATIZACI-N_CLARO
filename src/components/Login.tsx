import { useMsal } from '@azure/msal-react'
import { loginRequest } from '../auth/msalConfig'

function Login() {
  const { instance } = useMsal()

  const handleLogin = async () => {
    try {
      await instance.loginPopup(loginRequest)
    } catch (error) {
      console.error('Error al iniciar sesión:', error)
    }
  }

  return (
    <div className="min-h-screen flex items-center justify-center bg-[#0b0f19] px-4">
      <div className="w-full max-w-md">

        <div className="bg-slate-900 border border-slate-800 rounded-2xl shadow-2xl p-8">

          <div className="text-center mb-8">

            <div className="mx-auto mb-5 w-16 h-16 rounded-2xl bg-blue-600 flex items-center justify-center">
              <span className="text-3xl font-bold text-white">
                A
              </span>
            </div>

            <h1 className="text-3xl font-bold text-white">
              Automatización
            </h1>

            <p className="text-slate-400 mt-2">
              Inicia sesión para continuar
            </p>

          </div>

          <button
            onClick={handleLogin}
            className="w-full flex items-center justify-center gap-3 bg-blue-600 hover:bg-blue-700 text-white font-semibold py-3 px-4 rounded-lg transition-all duration-200"
          >
            Iniciar sesión con Microsoft
          </button>

          <p className="text-center text-xs text-slate-500 mt-6">
            Acceso protegido mediante Microsoft
          </p>

        </div>

      </div>
    </div>
  )
}

export default Login