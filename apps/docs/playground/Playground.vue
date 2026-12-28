<script setup lang="ts">
import { useData, withBase } from 'vitepress';
import { onBeforeUnmount, onMounted, ref } from 'vue';

const { lang } = useData();
const root = ref<HTMLElement>();
let dispose: (() => void) | undefined;
let gone = false;

// Loaded in the browser only: it builds its own DOM, and the library with it
// is weight the other pages do not need.
onMounted(async () => {
  const [{ mount }, { ENGLISH, KOREAN }] = await Promise.all([
    import('./mount'),
    import('./words'),
  ]);
  if (gone) return;
  dispose = mount(
    root.value!,
    lang.value === 'ko' ? KOREAN : ENGLISH,
    withBase('/samples/'),
  );
});
onBeforeUnmount(() => {
  gone = true;
  dispose?.();
});
</script>

<template>
  <div ref="root"></div>
</template>

<style src="./style.css"></style>
