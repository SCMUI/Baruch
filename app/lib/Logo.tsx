'use client';

export function showSeasonalLogo(date = new Date()) {
  const m = date.getMonth(); // 0=Jan, 11=Dec
  const d = date.getDate();
  // Show seasonal logo through Dec 27; revert to regular logo on Dec 28.
  return m === 11 && d <= 27;
}

export function LogoMark({src='/scm-ui-logo.png', alt='SCM UI logo', className='', imgClassName='', size=40}:{src?:string;alt?:string;className?:string;imgClassName?:string;size?:number}) {
  const seasonal = showSeasonalLogo();
  const chosen = seasonal ? '/scm-ui-logo-seasonal.png' : src;
  return (
    <span className={`logo-wrap ${className}`.trim()} style={{width:size,height:size,position:'relative',display:'inline-block',overflow:'visible'}}>
      <img src={chosen} alt={alt} className={imgClassName} style={{width:'100%',height:'100%',objectFit:'cover',borderRadius:'inherit',display:'block'}} onError={(e)=>{const img=e.currentTarget; if(img.src.endsWith('/scm-ui-logo-seasonal.png')) img.src=src;}} />
    </span>
  );
}
