import { expect } from "vitest";
import { OpenSheetMusicDisplay } from "../../../../src/OpenSheetMusicDisplay/OpenSheetMusicDisplay";
import { VexFlowMeasure } from "../../../../src/MusicalScore/Graphical/VexFlow/VexFlowMeasure";
import { TestUtils } from "../../../Util/TestUtils";

describe("Beams and the note heads of other voices", () => {
    type Stem = "up" | "down";

    let div: HTMLElement;
    let osmd: OpenSheetMusicDisplay;

    beforeEach(() => {
        div = TestUtils.getDivElement(document);
        div.style.width = "800px";
        osmd = new OpenSheetMusicDisplay(div, { autoResize: false, backend: "svg" });
    });

    afterEach(() => {
        osmd.dispose();
        div.remove();
    });

    function voice(id: number, type: string, duration: number, stem: Stem, pitches: string[]): string {
        return pitches.map((pitch, i) => {
            const beam: string = i === 0 ? "begin" : i === pitches.length - 1 ? "end" : "continue";
            const beams: string = `<beam number="1">${beam}</beam>` + (type === "16th" ? `<beam number="2">${beam}</beam>` : "");
            return `<note><pitch><step>${pitch[0]}</step><octave>${pitch[1]}</octave></pitch><duration>${duration}</duration>` +
                `<voice>${id}</voice><type>${type}</type><stem>${stem}</stem>${beams}</note>`;
        }).join("");
    }

    async function render(voice1: string, voice2: string): Promise<{ beam: any, otherNotes: any[] }> {
        await osmd.load(`<?xml version="1.0" encoding="UTF-8"?>
<score-partwise version="4.0"><part-list><score-part id="P1"><part-name>Piano</part-name></score-part></part-list>
<part id="P1"><measure number="1"><attributes><divisions>4</divisions><time><beats>1</beats><beat-type>4</beat-type></time>
<clef><sign>F</sign><line>4</line></clef></attributes>${voice1}<backup><duration>4</duration></backup>${voice2}</measure></part></score-partwise>`);
        osmd.render();
        const measure: any = osmd.GraphicSheet.MeasureList[0][0] as VexFlowMeasure;
        return { beam: measure.vfbeams[1][0], otherNotes: measure.vfVoices[2].getTickables() };
    }

    function stemLengths(beam: any): number[] {
        return beam.notes.map((note: any) => Math.abs(note.getStemExtents().baseY - note.getStemExtents().topY));
    }

    function addedStemLengths(beam: any): number[] {
        const lengths: number[] = stemLengths(beam);
        beam.postFormatted = false;
        beam.postFormat();
        return stemLengths(beam).map((length, i) => lengths[i] - length);
    }

    function headsTouched(beam: any, otherNotes: any[]): number {
        const height: number = beam.render_options.beam_width * (1 + (beam.getBeamCount() - 1) * 1.5);
        const [first, last]: any[] = [beam.notes[0], beam.notes[beam.notes.length - 1]];
        return otherNotes.filter(note => {
            const x: number = (note.getNoteHeadBeginX() + note.getNoteHeadEndX()) / 2;
            const outer: number = beam.getSlopeY(x, first.getStemX(), beam.getBeamYToDraw(), beam.slope);
            const inner: number = outer + beam.stem_direction * height;
            return x > first.getStemX() && x < last.getStemX() &&
                note.getYs().some((y: number) => y + 5 > Math.min(outer, inner) && y - 5 < Math.max(outer, inner));
        }).length;
    }

    const eighthsUp: string = voice(1, "eighth", 2, "up", ["G3", "E3"]);

    it("lengthens a stem-up beam until it clears the heads of a stem-down voice", async () => {
        const { beam, otherNotes } = await render(eighthsUp, voice(2, "16th", 1, "down", ["G3", "E4", "E3", "C4"]));
        expect(headsTouched(beam, otherNotes)).to.equal(0);
        const added: number[] = addedStemLengths(beam);
        expect(added[0]).to.be.greaterThan(0);
        expect(added[0]).to.be.at.most(30);
        expect(added[1]).to.be.closeTo(added[0], 0.001);
        expect(headsTouched(beam, otherNotes)).to.be.greaterThan(0);
    });

    it("lengthens a stem-down beam until it clears the heads of a stem-up voice", async () => {
        const { beam, otherNotes } = await render(
            voice(1, "eighth", 2, "down", ["G3", "B3"]), voice(2, "16th", 1, "up", ["G3", "B2", "B3", "D3"]));
        expect(headsTouched(beam, otherNotes)).to.equal(0);
    });

    it("keeps the same stems when rendered again", async () => {
        const { beam } = await render(eighthsUp, voice(2, "16th", 1, "down", ["G3", "E4", "E3", "C4"]));
        const lengths: number[] = stemLengths(beam);
        osmd.render();
        const again: any = (osmd.GraphicSheet.MeasureList[0][0] as any).vfbeams[1][0];
        stemLengths(again).forEach((length, i) => expect(length).to.be.closeTo(lengths[i], 0.001));
    });

    it("leaves the beam alone when the other voice's stems point the same way", async () => {
        const { beam } = await render(eighthsUp, voice(2, "16th", 1, "up", ["G3", "E4", "E3", "C4"]));
        addedStemLengths(beam).forEach(added => expect(added).to.be.closeTo(0, 0.001));
    });

    it("leaves the beam alone when clearing the heads would take too long a stem", async () => {
        const stack: string = ["D4", "F4", "A4", "C5"].map((pitch, i) =>
            `<note>${i > 0 ? "<chord/>" : ""}<pitch><step>${pitch[0]}</step><octave>${pitch[1]}</octave></pitch><duration>1</duration>` +
            "<voice>2</voice><type>16th</type><stem>down</stem></note>").join("");
        const { beam, otherNotes } = await render(eighthsUp,
            `<note><rest/><duration>1</duration><voice>2</voice><type>16th</type></note>${stack}` +
            "<note><rest/><duration>2</duration><voice>2</voice><type>eighth</type></note>");
        expect(headsTouched(beam, otherNotes)).to.be.greaterThan(0);
        addedStemLengths(beam).forEach(added => expect(added).to.be.closeTo(0, 0.001));
    });

    it("leaves the beam alone when it would land on a head of a third voice", async () => {
        const third: string = "<backup><duration>4</duration></backup>" + voice(3, "16th", 1, "up", ["G3", "A4", "E3", "E3"]);
        const { beam } = await render(eighthsUp, voice(2, "16th", 1, "down", ["G3", "E4", "E3", "C4"]) + third);
        addedStemLengths(beam).forEach(added => expect(added).to.be.closeTo(0, 0.001));
    });
});
