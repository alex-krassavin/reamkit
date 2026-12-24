/**
 * How wide a face says that its letters are on the average (`OS/2` xAvgCharWidth), in
 * 2048ths of the size: of the plain cut, and of the bold, the italic and the bold italic
 * where those differ. Word asks it for the space between a Latin letter and an East Asian
 * one after it (see `scriptGapPt`), and Ream often draws the words in a stand-in that has
 * another.
 *
 * One number a cut, read from the faces Office for Mac brings and macOS has.
 */
const WIDTHS = `
andale mono,courier new|1229
aptos|1148 1202 1150 1204
aptos light|1121 1121 1122 1121
aptos narrow|1063 1095 1063 1090
aptos semibold|1175 1175 1177 1175
arial|904 980 904 980
arial black|1131
arial narrow|741 803 741 803
arial unicode ms|904
avenir|1083
avenir next|932 995 922 985
baskerville old face|803
batangche,dotum,fangsong,gulim,gungsuh,hgmarugothicmpro,hgpminchoe,hgsminchoe,kaiti,mingliu,mingliu_hkscs,ms gothic,ms mincho,nsimsun,pmingliu,simhei,simsun|1024
book antiqua,palatino linotype|912 940 821 915
bookman old style|1008 1079 988 1102
calibri|1067 1098 1067 1099
calibri light|1065 1065 1067 1065
cambria|1260 1228 1111 1198
cambria math|1260
candara|1068 1082 1031 1059
century|951
century gothic|995 994 995 994
century schoolbook|951 1073 938 1054
comic sans ms|959 1014 959 1014
consolas|1126
constantia|1110 1176 1093 1166
corbel|1084 1131 1055 1111
dengxian|916 934 916 934
dengxian light|916
didot|1124 1165 1100 1165
franklin gothic book|863 863 867 863
franklin gothic medium|878 878 876 878
garamond|793 865 664 1161
georgia|901 1051 920 1073
gill sans mt|834 956 769 900
goudy old style|806 829 718 829
impact|838
lucida console|1234
lucida sans,lucida sans unicode|1003
malgun gothic|949 1000 949 1000
meiryo|1958 1967 1958 1967
meiryo ui|1099
microsoft jhenghei|959 987 959 987
microsoft sans serif|901
microsoft yahei|987 1040 987 1040
ms pgothic,ms ui gothic|856
ms pmincho|840
ms reference sans serif|1041
perpetua|737 873 653 796
rockwell|943 1007 912 971
tahoma|910 1036 910 1036
times new roman|821 874 823 844
trebuchet ms|929 970 939 986
tw cen mt|817 860 785 781
verdana|1041 1163 1041 1163
yu gothic|1972 1975 1972 1975
yu gothic light|1968
yu gothic ui|1103 1208 1103 1208
yu mincho|1984
`;

const BY_FAMILY: ReadonlyMap<string, ReadonlyArray<number>> = new Map(
  WIDTHS.trim()
    .split('\n')
    .flatMap((row) => {
      const [names, widths] = row.split('|') as [string, string];
      const cuts = widths.split(' ').map(Number);
      return names.split(',').map((name) => [name, cuts] as const);
    }),
);

/**
 * The average width of a family's letters.
 *
 * @param family The family, as the document names it.
 * @param bold   Whether the cut is bold.
 * @param italic Whether it is italic.
 * @returns It in 2048ths of the size; nothing for a family not in the table.
 */
export function averageLetterWidth(
  family: string | undefined,
  bold: boolean,
  italic: boolean,
): number | undefined {
  const cuts = BY_FAMILY.get(family?.trim().toLowerCase() ?? '');
  return cuts?.[(bold ? 1 : 0) + (italic ? 2 : 0)] ?? cuts?.[0];
}
