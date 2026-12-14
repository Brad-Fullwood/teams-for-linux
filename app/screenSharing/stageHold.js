// Stage hold for the presenting desk.
//
// A region share sends whatever the monitor shows in the shared rectangle, so a
// change of workspace would reach the call. This script puts a gate between the
// captured track and the track Teams sends. While the gate is held the call
// keeps the last frame that passed, and the capture keeps running. Frames wait
// DELAY_MS before they pass, so the frames captured between the workspace
// change and the hold command are dropped with the rest.
//
// The desk control service runs this file in the Teams page (main world) and
// calls globalThis.__tflStageHold.set(true|false). injectedScreenSharing.js
// passes each getDisplayMedia stream through wrap(). Tests load it with require.
(function () {
  const DELAY_MS = 400;
  const REPEAT_MS = 500;

  /**
   * The gate itself, without any browser API. push() takes a frame from the
   * capture, emit() receives the frames that may go to the call. A frame that
   * does not pass is closed.
   */
  function createGate({ emit, delayMs = DELAY_MS, setTimer = setTimeout }) {
    let held = false;
    let epoch = 0;
    return {
      get held() {
        return held;
      },
      set(on) {
        const next = on === true;
        // A new epoch drops every frame still waiting, also after a release.
        if (next !== held) epoch += 1;
        held = next;
        return held;
      },
      push(frame) {
        if (held) {
          frame.close();
          return;
        }
        const mine = epoch;
        setTimer(() => {
          if (mine === epoch) emit(frame);
          else frame.close();
        }, delayMs);
      },
    };
  }

  /**
   * A frame with the same picture and another timestamp, built from the pixels.
   * Chromium drops `new VideoFrame(frame, { timestamp })` of a captured frame
   * between the generator and the encoder without an error. With nothing
   * reaching the encoder, a guest who joins gets no key frame and no picture
   * (live test 2026-12-14).
   */
  async function restamp(frame, timestamp, VideoFrame) {
    const pixels = new Uint8Array(frame.allocationSize());
    const layout = await frame.copyTo(pixels);
    return new VideoFrame(pixels, {
      format: frame.format,
      codedWidth: frame.visibleRect.width,
      codedHeight: frame.visibleRect.height,
      timestamp,
      layout,
      colorSpace: frame.colorSpace?.toJSON?.(),
    });
  }

  /**
   * Returns a stream whose video track is fed through a gate, or the stream
   * itself when the browser lacks the insertable stream classes.
   */
  function wrap(stream, hold, deps = globalThis) {
    const source = stream?.getVideoTracks?.()[0];
    const { MediaStreamTrackProcessor, MediaStreamTrackGenerator, MediaStream, VideoFrame } = deps;
    if (!source || !MediaStreamTrackProcessor || !MediaStreamTrackGenerator || !MediaStream || !VideoFrame) return stream;

    const reader = new MediaStreamTrackProcessor({ track: source }).readable.getReader();
    const generator = new MediaStreamTrackGenerator({ kind: 'video' });
    const writer = generator.writable.getWriter();
    let last = null;
    let lastTimestamp = -1;
    let lastAt = 0;
    let repeat = null;
    let done = false;

    const finish = () => {
      if (done) return;
      done = true;
      clearInterval(repeat);
      hold.gates.delete(gate);
      reader.cancel().catch(() => {});
      writer.close().catch(() => {});
      source.stop();
      last?.close();
      last = null;
    };

    // Building a frame from pixels is asynchronous, so frames are written one
    // after the other to keep their order.
    let chain = Promise.resolve();
    const inTurn = (step, skip) => {
      chain = chain.then(() => (done ? skip?.() : step())).catch(finish);
    };

    const write = async (frame) => {
      lastTimestamp = frame.timestamp;
      lastAt = Date.now();
      await writer.write(frame);
      // The sink may or may not close a written frame, close() is safe twice.
      frame.close();
    };

    const send = (captured) => {
      if (done) {
        captured.close();
        return;
      }
      inTurn(async () => {
        last?.close();
        last = captured.clone();
        // Repeated frames moved the clock on. Timestamps must keep rising.
        if (captured.timestamp > lastTimestamp) return write(captured);
        captured.close();
        return write(await restamp(last, lastTimestamp + 1, VideoFrame));
      }, () => captured.close());
    };

    const gate = createGate({ emit: send });
    gate.set(hold.held);
    hold.gates.add(gate);

    // The encoder needs a frame to answer a key frame request from a guest who
    // joins or changes layout while the picture stands still.
    repeat = setInterval(() => {
      if (done || !last || Date.now() - lastAt < REPEAT_MS) return;
      inTurn(async () => {
        // A captured frame may have gone out while this one waited its turn.
        const idle = Date.now() - lastAt;
        if (idle < REPEAT_MS) return undefined;
        return write(await restamp(last, lastTimestamp + idle * 1000, VideoFrame));
      });
    }, REPEAT_MS);

    (async () => {
      for (;;) {
        const { value, done: ended } = await reader.read();
        if (ended) break;
        if (done) value.close();
        else gate.push(value);
      }
    })().catch(() => {}).finally(() => {
      // The capture ended by itself (portal closed). Tell Teams, which only
      // sees the generated track.
      if (done) return;
      finish();
      generator.stop();
      generator.dispatchEvent(new Event('ended'));
    });

    // Teams stops the track it was given. That has to end the real capture.
    const stop = generator.stop.bind(generator);
    generator.stop = () => {
      finish();
      stop();
    };
    // Teams reads the capture's settings (size, display surface) from the track.
    generator.getSettings = () => source.getSettings();
    generator.getConstraints = () => source.getConstraints();
    generator.getCapabilities = () => source.getCapabilities?.() ?? {};
    generator.applyConstraints = (constraints) => source.applyConstraints(constraints);
    generator.contentHint = source.contentHint || 'detail';
    try {
      Object.defineProperty(generator, 'label', { get: () => source.label });
    } catch {
      // The label stays the generator's own.
    }

    hold.wrapped += 1;
    return new MediaStream([generator, ...stream.getAudioTracks()]);
  }

  function createHold(deps = globalThis) {
    const hold = {
      held: false,
      wrapped: 0,
      gates: new Set(),
      set(on) {
        hold.held = on === true;
        for (const gate of hold.gates) gate.set(hold.held);
        return hold.status();
      },
      status() {
        return { held: hold.held, gated: hold.gates.size > 0 };
      },
      wrap(stream) {
        try {
          return wrap(stream, hold, deps);
        } catch (error) {
          console.error(`[STAGE_HOLD] The share runs without the gate: ${error.message}`);
          return stream;
        }
      },
    };
    return hold;
  }

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { createGate, createHold, restamp, DELAY_MS, REPEAT_MS };
  } else if (!globalThis.__tflStageHold) {
    globalThis.__tflStageHold = createHold();
  }
})();
