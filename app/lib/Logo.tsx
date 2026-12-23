\"use client\";
export function showSantaCap(date = new Date()) {
  const m = date.getMonth(); // 0=Jan, 11=Dec
  const d = date.getDate();
  return m === 11 && d <= 28; // show through Dec 28
}
export function LogoMark({src='/scm-ui-logo.png', alt='SCM UI logo', className='', imgClassName='', size=40}:{src?:string;alt?:string;className?:string;imgClassName?:string;size?:number}) {
  const santa = showSantaCap();
  return (
    <span className={logo-wrap } style={{width:size,height:size}}>
      <img src={src} alt={alt} className={imgClassName} style={{width:'100%',height:'100%',objectFit:'cover',borderRadius:'inherit'}} />
      {santa && (
        <svg className="santa-cap" viewBox="0 0 64 64" aria-hidden="true" focusable="false">
          <defs>
            <linearGradient id="capRed" x1="0" x2="1">
              <stop offset="0%" stopColor="#e85a5a"/>
              <stop offset="100%" stopColor="#c62828"/>
            </linearGradient>
          </defs>
          <path d="M10 44 C14 20 34 10 48 18 C52 20 55 24 56 30 L52 44 Z" fill="url(#capRed)"/>
          <path d="M48 18 C54 14 60 16 60 22 C60 27 56 30 52 31" fill="none" stroke="#c62828" strokeWidth="2"/>
          <circle cx="58" cy="24" r="5" fill="#fff" stroke="#f1f1f1" strokeWidth="1"/>
          <rect x="7" y="40" width="48" height="12" rx="6" fill="#fff" stroke="#f3f3f3"/>
          <path d="M18 40 C22 26 36 20 46 24" fill="none" stroke="#ffffff55" strokeWidth="2" strokeLinecap="round"/>
        </svg>
      )}
    </span>
  );
}
