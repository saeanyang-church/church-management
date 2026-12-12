// 주보·출석 화면 공용 확대·축소. 처음 열 때는 종이가 창 폭에 들어가게 줄인다(폰·좁은 창).
// CSS zoom 을 써서 줄인 만큼 차지하는 폭도 줄어든다(transform 은 폭이 그대로라 가로로 넘친다).
function setupZoom(target) {
  const slider = document.getElementById('zoom-slider');
  const set = v => {
    v = Math.min(+slider.max, Math.max(+slider.min, v));
    target.style.zoom = v / 100;
    slider.value = v;
  };
  slider.addEventListener('input', () => set(+slider.value));
  document.getElementById('zoom-out').addEventListener('click', () => set(+slider.value - 10));
  document.getElementById('zoom-in').addEventListener('click', () => set(+slider.value + 10));
  target.classList.add('zoomable');
  target.style.zoom = 1;
  const fit = Math.floor((document.documentElement.clientWidth - 16) / target.offsetWidth * 100);
  slider.min = Math.min(+slider.min, Math.max(20, fit));
  set(Math.min(100, fit));
}
