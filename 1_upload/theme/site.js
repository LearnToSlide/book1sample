// 휴대폰에서는 목차를 접은 채로 시작한다.
const side = document.querySelector('.side')
if (side && matchMedia('(max-width: 860px)').matches) side.open = false

// 애니메이션이 알려 준 높이에 맞춰 칸 크기를 조절한다.
addEventListener('message', event => {
  const height = Number(event.data?.animationHeight)
  if (!(height > 0 && height < 3000)) return
  for (const frame of document.querySelectorAll('.animation iframe')) {
    if (frame.contentWindow === event.source) frame.style.height = `${Math.ceil(height)}px`
  }
})
